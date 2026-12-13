import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  BookOpen,
  Check,
  Copy,
  Eye,
  EyeOff,
  GripVertical,
  ImagePlus,
  KeyRound,
  Lock,
  Pencil,
  Plus,
  Printer,
  RefreshCw,
  Search,
  Trash2,
  Upload,
  User,
  UserCheck,
} from 'lucide-react';
import {
  AccountRole,
  PortalDatabase,
  SystemSettings,
  Teacher,
  TeacherAccountSyncInput,
  TeacherEmploymentStatus,
  UserAccount,
} from '../types';
import {
  exportDatasetToPdf,
  exportDatasetToWordDoc,
  exportRowsToXls,
  exportRowsToXlsx,
  printDatasetExact,
} from '../utils/exportHelpers';
import {
  compactClassList,
  compareClassNames,
  compressImageFileToDataUrl,
  DEFAULT_ADMIN_EMAIL,
  formatSpecialClassTag,
  formatTeacherAssignmentsSummary,
  getAllTeacherClasses,
  getTeacherClassesForSubject,
  getTeacherDummyPhoto,
  getTeacherSubjects,
  getTodayISO,
  isNonTeachingSubjectLabel,
  isSpecialClass,
  normalizeEmailId,
  normalizePhotoInputUrl,
  normalizeTeacherSubjectClasses,
} from '../utils/portalHelpers';
import { ConfirmDialogState } from './FeedbackUI';
import { FormModal } from './FormModal';
import { PersonAvatar } from './PersonAvatar';
import { TableExportToolbar } from './TableExportToolbar';
import { resolveUserRoleScope } from '../utils/rolePermissions';

const ACCOUNT_ROLE_OPTIONS: AccountRole[] = [
  'Guru Mapel',
  'Wali Kelas',
  'Guru BK',
  'Kepala Sekolah',
  'Admin',
];

function mapPositionToDefaultRole(position: string): AccountRole {
  const norm = position.trim().toLowerCase();
  if (norm === 'kepala sekolah') return 'Kepala Sekolah';
  if (norm === 'wali kelas') return 'Wali Kelas';
  if (norm === 'guru bk' || norm === 'bimbingan konseling' || norm === 'konselor') {
    return 'Guru BK';
  }
  if (norm.includes('admin') || norm.includes('operator')) {
    return 'Admin';
  }
  return 'Guru Mapel';
}

function findLinkedAccountForTeacher(
  accounts: UserAccount[],
  teacher: Pick<Teacher, 'id' | 'email' | 'nip' | 'name'>
): UserAccount | undefined {
  const makeAccTeacherSuffix = (email: string) => {
    const clean = normalizeEmailId(email)
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-|-$/g, '');
    return `tch-acc-${clean}`;
  };

  const byId = accounts.find((a) => {
    const suffix = makeAccTeacherSuffix(a.email || a.id);
    return teacher.id === suffix || teacher.id.endsWith(`__${suffix}`);
  });
  if (byId) return byId;

  const emailLower = normalizeEmailId(teacher.email || '');
  if (emailLower) {
    const byEmail = accounts.find(
      (a) => normalizeEmailId(a.email || a.id) === emailLower
    );
    if (byEmail) return byEmail;
  }

  const nipLower = (teacher.nip || '').trim().toLowerCase();
  if (nipLower) {
    const byNip = accounts.find(
      (a) => (a.nip || '').trim().toLowerCase() === nipLower
    );
    if (byNip) return byNip;
  }

  const nameLower = (teacher.name || '').trim().toLowerCase();
  if (nameLower) {
    const byName = accounts.find(
      (a) => (a.name || '').trim().toLowerCase() === nameLower
    );
    if (byName) return byName;
  }
  return undefined;
}

function suggestUsernameFromTeacher(name: string, email: string): string {
  const trimmedEmail = email.trim();
  if (trimmedEmail.includes('@')) {
    const prefix = trimmedEmail
      .split('@')[0]
      .toLowerCase()
      .replace(/[^a-z0-9._-]/g, '');
    if (prefix.length >= 3) return prefix.slice(0, 40);
  }
  const baseName = name
    .split(',')[0]
    .replace(/^\s*(prof|drs|dra|dr|ir|h|hj)\.?\s+/gi, '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9\s._-]/g, ' ')
    .trim()
    .replace(/\s+/g, '.')
    .replace(/\.+/g, '.')
    .replace(/^[._-]+|[._-]+$/g, '');
  if (baseName.length >= 3) return baseName.slice(0, 40);
  return '';
}

interface TeachersViewProps {
  db: PortalDatabase;
  onUpsertTeacher: (
    teacher: Teacher,
    accountInput?: TeacherAccountSyncInput
  ) => Promise<{ ok: boolean; error?: string }> | { ok: boolean; error?: string } | void;
  onImportTeachersBatch: (incoming: Omit<Teacher, 'id'>[]) => { added: number; updated: number };
  onDeleteTeacher: (id: string) => void;
  onDeleteTeachersBatch: (ids: string[]) => void;
  onSyncFromAccounts?: () => { added: number; updated?: number; scheduleLinks?: number };
  onUpdateSettings?: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onOpenPrintForTeacher?: (teacher: Teacher) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

const EMPLOYMENT_TYPES: TeacherEmploymentStatus[] = [
  'PNS',
  'PPPK',
  'Tetap Yayasan',
  'Honorer',
];

const STANDARD_TEACHER_POSITIONS: string[] = [
  'Guru Mata Pelajaran',
  'Wali Kelas',
  'Guru BK',
  'Kepala Sekolah',
  'Wakil Kepala Sekolah',
  'Wakasek Kurikulum',
  'Wakasek Kesiswaan',
  'Wakasek Sarpras',
  'Wakasek Humas',
  'Pembina OSIS / Ekstrakurikuler',
  'Kepala Perpustakaan',
  'Kepala Laboratorium',
  'Tata Usaha (TU)',
  'Admin / Operator Sekolah',
];

const STANDARD_SUBJECT_OPTIONS: string[] = [
  'Pendidikan Agama',
  'Pendidikan Pancasila / PPKn',
  'Bahasa Indonesia',
  'Bahasa Inggris',
  'Matematika',
  'Matematika Wajib',
  'Matematika Peminatan',
  'Sejarah',
  'Fisika',
  'Kimia',
  'Biologi',
  'Geografi',
  'Ekonomi',
  'Sosiologi',
  'Informatika',
  'Seni Budaya',
  'PJOK',
  'Prakarya & Kewirausahaan',
  'Bahasa Daerah',
  'IPA',
  'IPS',
  'Bimbingan Konseling',
  'Umum / Non-Mapel',
  'Semua Mata Pelajaran',
];

const NON_TEACHING_POSITIONS = new Set([
  'Kepala Sekolah',
  'Tata Usaha (TU)',
  'Admin / Operator Sekolah',
]);

const TEACHER_IMPORT_HEADERS = [
  'NIP',
  'Nama Lengkap',
  'L/P',
  'Jabatan',
  'Mata Pelajaran',
  'Kepegawaian',
  'Status',
  'Email',
  'No HP',
  'Alamat',
];

interface TeacherFormDraft {
  editingId: string | null;
  nip: string;
  name: string;
  position: string;
  customPositionMode: boolean;
  selectedSubjects: string[];
  subjectClassesMap: Record<string, string[]>;
  customSubjectInput: string;
  customClassInputs: Record<string, string>;
  email: string;
  phone: string;
  gender: 'L' | 'P' | '';
  employmentStatus: TeacherEmploymentStatus | '';
  status: 'Aktif' | 'Cuti' | 'Nonaktif' | '';
  address: string;
  photo: string;
  createAccount: boolean;
  linkedAccountId: string | null;
  accountUsername: string;
  accountRole: AccountRole;
  accountRoleTouched: boolean;
}

function readTeacherFormDraft(key: string): TeacherFormDraft | null {
  try {
    const raw = window.sessionStorage.getItem(key);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<TeacherFormDraft>;
    if (!parsed || typeof parsed !== 'object') return null;
    const validAccountRole: AccountRole =
      parsed.accountRole === 'Admin' ||
      parsed.accountRole === 'Guru Mapel' ||
      parsed.accountRole === 'Wali Kelas' ||
      parsed.accountRole === 'Guru BK' ||
      parsed.accountRole === 'Kepala Sekolah'
        ? parsed.accountRole
        : 'Guru Mapel';
    return {
      editingId: typeof parsed.editingId === 'string' ? parsed.editingId : null,
      nip: typeof parsed.nip === 'string' ? parsed.nip : '',
      name: typeof parsed.name === 'string' ? parsed.name : '',
      position: typeof parsed.position === 'string' ? parsed.position : '',
      customPositionMode: Boolean(parsed.customPositionMode),
      selectedSubjects: Array.isArray(parsed.selectedSubjects)
        ? parsed.selectedSubjects.filter((s): s is string => typeof s === 'string')
        : [],
      subjectClassesMap:
        parsed.subjectClassesMap && typeof parsed.subjectClassesMap === 'object'
          ? parsed.subjectClassesMap
          : {},
      customSubjectInput: typeof parsed.customSubjectInput === 'string' ? parsed.customSubjectInput : '',
      customClassInputs:
        parsed.customClassInputs && typeof parsed.customClassInputs === 'object'
          ? parsed.customClassInputs
          : {},
      email: typeof parsed.email === 'string' ? parsed.email : '',
      phone: typeof parsed.phone === 'string' ? parsed.phone : '',
      gender: parsed.gender === 'L' || parsed.gender === 'P' ? parsed.gender : '',
      employmentStatus:
        parsed.employmentStatus === 'PNS' ||
        parsed.employmentStatus === 'PPPK' ||
        parsed.employmentStatus === 'Tetap Yayasan' ||
        parsed.employmentStatus === 'Honorer'
          ? parsed.employmentStatus
          : '',
      status:
        parsed.status === 'Aktif' || parsed.status === 'Cuti' || parsed.status === 'Nonaktif'
          ? parsed.status
          : '',
      address: typeof parsed.address === 'string' ? parsed.address : '',
      photo: typeof parsed.photo === 'string' ? parsed.photo : '',
      createAccount: typeof parsed.createAccount === 'boolean' ? parsed.createAccount : true,
      linkedAccountId: typeof parsed.linkedAccountId === 'string' ? parsed.linkedAccountId : null,
      accountUsername: typeof parsed.accountUsername === 'string' ? parsed.accountUsername : '',
      accountRole: validAccountRole,
      accountRoleTouched: Boolean(parsed.accountRoleTouched),
    };
  } catch {
    return null;
  }
}

function writeTeacherFormDraft(key: string, draft: TeacherFormDraft) {
  try {
    window.sessionStorage.setItem(key, JSON.stringify(draft));
  } catch {
    try {
      const compact: TeacherFormDraft = {
        ...draft,
        photo: draft.photo.startsWith('data:') ? '' : draft.photo,
      };
      window.sessionStorage.setItem(key, JSON.stringify(compact));
    } catch {
      // ignore storage quota errors
    }
  }
}

function clearTeacherFormDraft(key: string) {
  try {
    window.sessionStorage.removeItem(key);
  } catch {
    // ignore storage errors
  }
}

export function TeachersView({
  db,
  onUpsertTeacher,
  onImportTeachersBatch,
  onDeleteTeacher,
  onDeleteTeachersBatch,
  onSyncFromAccounts,
  onUpdateSettings,
  onOpenPrintForTeacher,
  onToast,
  onConfirm,
}: TeachersViewProps) {
  const { teachers, students, accounts, settings } = db;
  const roleScope = useMemo(() => resolveUserRoleScope(db), [db]);
  const { caps } = roleScope;

  const handleSyncFromAccounts = () => {
    if (!caps.canManageTeachers) {
      onToast('error', 'Hanya Admin yang dapat menyinkronkan data guru.');
      return;
    }
    if (!onSyncFromAccounts) return;
    const { added, updated = 0, scheduleLinks = 0 } = onSyncFromAccounts();
    const parts: string[] = [];
    if (added > 0) parts.push(`${added} guru ditambahkan`);
    if (updated > 0) parts.push(`${updated} data guru diperbarui`);
    if (scheduleLinks > 0) parts.push(`${scheduleLinks} tautan mapel/kelas dari jadwal disinkronkan`);
    if (parts.length > 0) {
      onToast('success', `Sinkronisasi Data Guru selesai: ${parts.join(', ')}.`);
    } else {
      onToast(
        'info',
        'Semua akun, jadwal mengajar, mata pelajaran, dan kelas di Data Guru sudah tersinkronisasi.'
      );
    }
  };

  const positionOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    const pushUnique = (val: string) => {
      const trimmed = val.trim();
      const lower = trimmed.toLowerCase();
      if (!trimmed || seen.has(lower)) return;
      seen.add(lower);
      list.push(trimmed);
    };
    STANDARD_TEACHER_POSITIONS.forEach(pushUnique);
    teachers.forEach((t) => pushUnique(t.position));
    return list;
  }, [teachers]);

  const subjectOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    const pushUnique = (val: string) => {
      const trimmed = val.trim();
      const lower = trimmed.toLowerCase();
      if (
        !trimmed ||
        trimmed === '-' ||
        trimmed === 'Semua Mata Pelajaran' ||
        seen.has(lower)
      ) {
        return;
      }
      seen.add(lower);
      list.push(trimmed);
    };
    settings.masterSubjects.forEach(pushUnique);
    if (settings.masterSubjects.length === 0) {
      STANDARD_SUBJECT_OPTIONS.forEach(pushUnique);
    }
    return list;
  }, [settings.masterSubjects]);

  const classOptions = useMemo(() => {
    const set = new Set<string>(settings.masterClasses);
    Object.keys(settings.specialClassMemberships || {}).forEach((cls) => {
      if (cls) set.add(cls);
    });
    students.forEach((s) => {
      if (s.className) set.add(s.className);
    });
    teachers.forEach((t) => {
      getAllTeacherClasses(t).forEach((c) => set.add(c));
    });
    return Array.from(set).filter(Boolean).sort(compareClassNames);
  }, [settings.masterClasses, settings.specialClassMemberships, students, teachers]);

  const [editingId, setEditingId] = useState<string | null>(null);
  const [nip, setNip] = useState('');
  const [name, setName] = useState('');
  const [position, setPosition] = useState('');
  const [customPositionMode, setCustomPositionMode] = useState(false);
  const [selectedSubjects, setSelectedSubjects] = useState<string[]>([]);
  const [subjectClassesMap, setSubjectClassesMap] = useState<Record<string, string[]>>({});
  const [customSubjectInput, setCustomSubjectInput] = useState('');
  const [customClassInputs, setCustomClassInputs] = useState<Record<string, string>>({});
  const [draggedMasterSubjIdx, setDraggedMasterSubjIdx] = useState<number | null>(null);
  const [dragOverMasterSubjIdx, setDragOverMasterSubjIdx] = useState<number | null>(null);
  const [draggedAssignedSubj, setDraggedAssignedSubj] = useState<string | null>(null);
  const [dragOverAssignedSubj, setDragOverAssignedSubj] = useState<string | null>(null);
  const [email, setEmail] = useState('');
  const [phone, setPhone] = useState('');
  const [gender, setGender] = useState<'L' | 'P' | ''>('');
  const [employmentStatus, setEmploymentStatus] = useState<TeacherEmploymentStatus | ''>('');
  const [status, setStatus] = useState<'Aktif' | 'Cuti' | 'Nonaktif' | ''>('');
  const [address, setAddress] = useState('');
  const [photo, setPhoto] = useState('');
  const [createAccount, setCreateAccount] = useState(true);
  const [linkedAccountId, setLinkedAccountId] = useState<string | null>(null);
  const [accountUsername, setAccountUsername] = useState('');
  const [accountPassword, setAccountPassword] = useState('');
  const [showAccountPassword, setShowAccountPassword] = useState(false);
  const [accountRole, setAccountRole] = useState<AccountRole>('Guru Mapel');
  const [accountRoleTouched, setAccountRoleTouched] = useState(false);
  const [submitting, setSubmitting] = useState(false);

  // Import state
  const [pasteText, setPasteText] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Filters & Multi-Select
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState('');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [expandedSubjectTeacherIds, setExpandedSubjectTeacherIds] = useState<Set<string>>(
    new Set()
  );
  const [formModalOpen, setFormModalOpen] = useState(false);
  const [importModalOpen, setImportModalOpen] = useState(false);

  const linkedAccount = useMemo(() => {
    if (linkedAccountId) {
      const exact = accounts.find((a) => a.id === linkedAccountId);
      if (exact) return exact;
    }
    if (editingId) {
      const currentTeacher = teachers.find((t) => t.id === editingId);
      if (currentTeacher) {
        return findLinkedAccountForTeacher(accounts, currentTeacher);
      }
    }
    return undefined;
  }, [accounts, linkedAccountId, editingId, teachers]);

  const isProtectedBootstrapAccount = Boolean(
    linkedAccount && normalizeEmailId(linkedAccount.email || linkedAccount.id) === DEFAULT_ADMIN_EMAIL
  );

  const draftStorageKey = useMemo(
    () =>
      `portal_eguru_teacher_draft:${(db.session.email || 'anon').toLowerCase()}:${db.session.academicYear}:${db.session.semester}`,
    [db.session.email, db.session.academicYear, db.session.semester]
  );
  const hydratedDraftKeyRef = useRef<string | null>(null);

  useEffect(() => {
    if (hydratedDraftKeyRef.current === draftStorageKey) return;
    hydratedDraftKeyRef.current = draftStorageKey;
    if (!caps.canManageTeachers) return;

    const saved = readTeacherFormDraft(draftStorageKey);
    if (!saved) return;

    setEditingId(saved.editingId);
    setNip(saved.nip);
    setName(saved.name);
    setPosition(saved.position);
    setCustomPositionMode(saved.customPositionMode);
    setSelectedSubjects(saved.selectedSubjects);
    setSubjectClassesMap(saved.subjectClassesMap);
    setCustomSubjectInput(saved.customSubjectInput);
    setCustomClassInputs(saved.customClassInputs);
    setEmail(saved.email);
    setPhone(saved.phone);
    setGender(saved.gender);
    setEmploymentStatus(saved.employmentStatus);
    setStatus(saved.status);
    setAddress(saved.address);
    setPhoto(saved.photo);
    setCreateAccount(saved.createAccount);
    setLinkedAccountId(saved.linkedAccountId);
    setAccountUsername(saved.accountUsername);
    setAccountPassword('');
    setShowAccountPassword(false);
    setAccountRole(saved.accountRole);
    setAccountRoleTouched(saved.accountRoleTouched);
    setFormModalOpen(true);
  }, [draftStorageKey, caps.canManageTeachers]);

  useEffect(() => {
    if (hydratedDraftKeyRef.current !== draftStorageKey) return;
    if (!caps.canManageTeachers || !formModalOpen) {
      clearTeacherFormDraft(draftStorageKey);
      return;
    }
    writeTeacherFormDraft(draftStorageKey, {
      editingId,
      nip,
      name,
      position,
      customPositionMode,
      selectedSubjects,
      subjectClassesMap,
      customSubjectInput,
      customClassInputs,
      email,
      phone,
      gender,
      employmentStatus,
      status,
      address,
      photo,
      createAccount,
      linkedAccountId,
      accountUsername,
      accountRole,
      accountRoleTouched,
    });
  }, [
    draftStorageKey,
    caps.canManageTeachers,
    formModalOpen,
    editingId,
    nip,
    name,
    position,
    customPositionMode,
    selectedSubjects,
    subjectClassesMap,
    customSubjectInput,
    customClassInputs,
    email,
    phone,
    gender,
    employmentStatus,
    status,
    address,
    photo,
    createAccount,
    linkedAccountId,
    accountUsername,
    accountRole,
    accountRoleTouched,
  ]);

  const formSubjectOptions = useMemo(() => {
    const seen = new Set(subjectOptions.map((s) => s.toLowerCase()));
    const extras: string[] = [];
    const pushExtra = (val: string) => {
      const trimmed = val.trim();
      const lower = trimmed.toLowerCase();
      if (
        !trimmed ||
        trimmed === '-' ||
        trimmed === 'Semua Mata Pelajaran' ||
        seen.has(lower)
      ) {
        return;
      }
      seen.add(lower);
      extras.push(trimmed);
    };
    selectedSubjects.forEach(pushExtra);
    if (position.trim() === 'Guru BK') pushExtra('Bimbingan Konseling');
    if (NON_TEACHING_POSITIONS.has(position.trim())) pushExtra('Umum / Non-Mapel');
    return [...subjectOptions, ...extras];
  }, [subjectOptions, selectedSubjects, position]);

  const formClassOptions = useMemo(() => {
    const set = new Set<string>(classOptions);
    Object.values(subjectClassesMap).forEach((arr) => {
      arr.forEach((cls) => {
        if (cls.trim()) set.add(cls.trim());
      });
    });
    return Array.from(set).sort(compareClassNames);
  }, [classOptions, subjectClassesMap]);

  const classLevelGroups = useMemo(() => {
    const groups = new Map<string, string[]>();
    formClassOptions.forEach((cls) => {
      if (isSpecialClass(cls, settings.specialClassMemberships)) return;
      const prefix = cls.split(/[-\s]/)[0]?.trim();
      if (!prefix) return;
      const arr = groups.get(prefix) || [];
      arr.push(cls);
      groups.set(prefix, arr);
    });
    return Array.from(groups.entries()).filter(([, list]) => list.length >= 2);
  }, [formClassOptions, settings.specialClassMemberships]);

  const specialFormClasses = useMemo(
    () =>
      formClassOptions.filter((cls) =>
        isSpecialClass(cls, settings.specialClassMemberships)
      ),
    [formClassOptions, settings.specialClassMemberships]
  );

  const resetForm = (defaultCreateAccount = true) => {
    setEditingId(null);
    setNip('');
    setName('');
    setPosition('');
    setCustomPositionMode(false);
    setSelectedSubjects([]);
    setSubjectClassesMap({});
    setCustomSubjectInput('');
    setCustomClassInputs({});
    setDraggedMasterSubjIdx(null);
    setDragOverMasterSubjIdx(null);
    setDraggedAssignedSubj(null);
    setDragOverAssignedSubj(null);
    setEmail('');
    setPhone('');
    setGender('');
    setEmploymentStatus('');
    setStatus('');
    setAddress('');
    setPhoto('');
    setCreateAccount(defaultCreateAccount);
    setLinkedAccountId(null);
    setAccountUsername('');
    setAccountPassword('');
    setShowAccountPassword(false);
    setAccountRole('Guru Mapel');
    setAccountRoleTouched(false);
  };

  const handlePhotoUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      onToast('error', 'Ukuran foto maksimal 2 MB.');
      return;
    }
    const compressed = await compressImageFileToDataUrl(file, 420, 200000);
    setPhoto(compressed);
    onToast('success', 'Foto guru berhasil diunggah ke pratinjau. Klik Simpan untuk menyimpan.');
  };

  const handlePositionSelectChange = (val: string) => {
    if (val === '__CUSTOM__') {
      setCustomPositionMode(true);
      setPosition('');
      return;
    }
    setCustomPositionMode(false);
    setPosition(val);
    if (!accountRoleTouched && !linkedAccount) {
      setAccountRole(mapPositionToDefaultRole(val));
    }
    if (val === 'Guru BK' && selectedSubjects.length === 0) {
      setSelectedSubjects(['Bimbingan Konseling']);
    } else if (NON_TEACHING_POSITIONS.has(val) && selectedSubjects.length === 0) {
      setSelectedSubjects(['Umum / Non-Mapel']);
    }
  };

  const toggleSubjectSelection = (subj: string) => {
    setSelectedSubjects((prev) => {
      const lower = subj.toLowerCase();
      const exists = prev.some((s) => s.toLowerCase() === lower);
      if (exists) {
        return prev.filter((s) => s.toLowerCase() !== lower);
      }
      if (subj === 'Umum / Non-Mapel') {
        return ['Umum / Non-Mapel'];
      }
      return [...prev.filter((s) => s !== 'Umum / Non-Mapel'), subj];
    });
  };

  const handleAddCustomSubject = () => {
    const rawItems = customSubjectInput
      .split(/[,;]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (rawItems.length === 0) return;

    const validNewItems = rawItems.filter((item) => !isNonTeachingSubjectLabel(item));
    setSelectedSubjects((prev) => {
      const next = prev.filter((s) => s !== 'Umum / Non-Mapel');
      const seen = new Set(next.map((s) => s.toLowerCase()));
      validNewItems.forEach((item) => {
        if (!seen.has(item.toLowerCase())) {
          seen.add(item.toLowerCase());
          next.push(item);
        }
      });
      return next;
    });

    if (onUpdateSettings && validNewItems.length > 0) {
      onUpdateSettings((prev) => {
        const existingLower = new Set(prev.masterSubjects.map((s) => s.trim().toLowerCase()));
        const additions = validNewItems.filter((item) => !existingLower.has(item.toLowerCase()));
        if (additions.length === 0) return prev;
        return {
          ...prev,
          masterSubjects: [...prev.masterSubjects, ...additions],
        };
      });
    }

    setCustomSubjectInput('');
  };

  const handleReorderMasterSubjectOption = (fromIdx: number, toIdx: number) => {
    if (
      fromIdx === toIdx ||
      fromIdx < 0 ||
      toIdx < 0 ||
      fromIdx >= formSubjectOptions.length ||
      toIdx >= formSubjectOptions.length
    ) {
      setDraggedMasterSubjIdx(null);
      setDragOverMasterSubjIdx(null);
      return;
    }

    const nextOptions = [...formSubjectOptions];
    const [moved] = nextOptions.splice(fromIdx, 1);
    if (moved !== undefined) {
      nextOptions.splice(toIdx, 0, moved);
    }

    const orderMap = new Map(nextOptions.map((s, idx) => [s.toLowerCase(), idx]));

    setSelectedSubjects((prev) => {
      if (prev.length <= 1) return prev;
      return [...prev].sort((a, b) => {
        const ia = orderMap.get(a.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
        const ib = orderMap.get(b.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
        return ia - ib;
      });
    });

    if (onUpdateSettings) {
      onUpdateSettings((prev) => {
        const masterLower = new Set(prev.masterSubjects.map((s) => s.trim().toLowerCase()));
        const reorderedMaster = nextOptions.filter(
          (item) =>
            masterLower.has(item.toLowerCase()) ||
            (prev.masterSubjects.length === 0 && !isNonTeachingSubjectLabel(item))
        );
        const reorderedLower = new Set(reorderedMaster.map((s) => s.toLowerCase()));
        prev.masterSubjects.forEach((orig) => {
          if (!reorderedLower.has(orig.trim().toLowerCase())) {
            reorderedMaster.push(orig);
          }
        });
        return {
          ...prev,
          masterSubjects: reorderedMaster,
        };
      });
    }

    setDraggedMasterSubjIdx(null);
    setDragOverMasterSubjIdx(null);
  };

  const handleReorderAssignedSubject = (fromSubj: string, toSubj: string) => {
    if (!fromSubj || !toSubj || fromSubj === toSubj) {
      setDraggedAssignedSubj(null);
      setDragOverAssignedSubj(null);
      return;
    }
    setSelectedSubjects((prev) => {
      const fromIdx = prev.indexOf(fromSubj);
      const toIdx = prev.indexOf(toSubj);
      if (fromIdx < 0 || toIdx < 0 || fromIdx === toIdx) return prev;
      const next = [...prev];
      const [moved] = next.splice(fromIdx, 1);
      next.splice(toIdx, 0, moved);
      return next;
    });
    setDraggedAssignedSubj(null);
    setDragOverAssignedSubj(null);
  };

  const toggleClassForSubject = (subj: string, cls: string) => {
    setSubjectClassesMap((prev) => {
      const current = prev[subj] || [];
      const exists = current.includes(cls);
      const nextList = exists
        ? current.filter((c) => c !== cls)
        : [...current, cls].sort(compareClassNames);
      return { ...prev, [subj]: nextList };
    });
  };

  const setClassesForSubject = (subj: string, classes: string[]) => {
    const unique = Array.from(new Set(classes.map((c) => c.trim()).filter(Boolean))).sort(
      compareClassNames
    );
    setSubjectClassesMap((prev) => ({ ...prev, [subj]: unique }));
  };

  const toggleClassGroupForSubject = (subj: string, groupClasses: string[]) => {
    const current = subjectClassesMap[subj] || [];
    const allInGroupSelected = groupClasses.every((c) => current.includes(c));
    if (allInGroupSelected) {
      setClassesForSubject(
        subj,
        current.filter((c) => !groupClasses.includes(c))
      );
    } else {
      setClassesForSubject(subj, [...current, ...groupClasses]);
    }
  };

  const handleAddCustomClassForSubject = (subj: string) => {
    const raw = (customClassInputs[subj] || '')
      .split(/[,;]+/)
      .map((c) => c.trim())
      .filter(Boolean);
    if (raw.length === 0) return;
    const current = subjectClassesMap[subj] || [];
    setClassesForSubject(subj, [...current, ...raw]);
    setCustomClassInputs((prev) => ({ ...prev, [subj]: '' }));
  };

  const handleCopyClassesToAllSubjects = (sourceSubj: string) => {
    const sourceClasses = subjectClassesMap[sourceSubj] || [];
    setSubjectClassesMap((prev) => {
      const next = { ...prev };
      teachingSelectedSubjects.forEach((subj) => {
        next[subj] = [...sourceClasses];
      });
      return next;
    });
    onToast(
      'info',
      `Daftar ${sourceClasses.length} kelas dari "${sourceSubj}" disalin ke semua mata pelajaran dipilih.`
    );
  };

  const teachingSelectedSubjects = useMemo(
    () => selectedSubjects.filter((s) => !isNonTeachingSubjectLabel(s)),
    [selectedSubjects]
  );

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim() || !gender || !position.trim() || !employmentStatus || !status) {
      onToast(
        'error',
        'Nama Guru, Jenis Kelamin, Jabatan, Status Kepegawaian, dan Status Aktif wajib diisi.'
      );
      return;
    }

    const shouldSyncAccount = createAccount || Boolean(linkedAccount);
    let accountPayload: TeacherAccountSyncInput | undefined;

    if (shouldSyncAccount) {
      const cleanUsername = accountUsername.trim().toLowerCase();
      const rawEmailLower = normalizeEmailId(email);
      const existingAccEmail = linkedAccount
        ? normalizeEmailId(linkedAccount.email || linkedAccount.id)
        : '';

      if (!rawEmailLower && !cleanUsername && !existingAccEmail) {
        onToast(
          'error',
          'Isi Username Login (atau Email) untuk membuat akun, atau hapus centang opsi buat akun.'
        );
        return;
      }

      if (cleanUsername && !/^[a-z0-9._-]{3,40}$/.test(cleanUsername)) {
        onToast(
          'error',
          'Username harus 3–40 karakter (huruf kecil, angka, titik, garis bawah, atau tanda hubung).'
        );
        return;
      }

      const resolvedAccEmail =
        existingAccEmail === DEFAULT_ADMIN_EMAIL
          ? DEFAULT_ADMIN_EMAIL
          : rawEmailLower ||
            (existingAccEmail && !existingAccEmail.endsWith('@akun.portal')
              ? existingAccEmail
              : cleanUsername
                ? `${cleanUsername}@akun.portal`
                : existingAccEmail);

      if (!resolvedAccEmail || !/^[^@]+@[^@]+\.[^@]+$/.test(resolvedAccEmail)) {
        onToast('error', 'Alamat Email akun tidak valid.');
        return;
      }

      if (accountPassword && accountPassword.length < 6) {
        onToast('error', 'Password minimal 6 karakter.');
        return;
      }

      if (!rawEmailLower && !linkedAccount?.hasPassword && !accountPassword) {
        onToast(
          'error',
          'Password minimal 6 karakter wajib diisi jika akun dibuat tanpa Email Google.'
        );
        return;
      }

      if (cleanUsername && !linkedAccount?.hasPassword && !accountPassword) {
        onToast(
          'error',
          'Isi password (min. 6 karakter) untuk mengaktifkan login dengan username.'
        );
        return;
      }

      const duplicateEmail = accounts.find(
        (a) =>
          normalizeEmailId(a.email || a.id) === resolvedAccEmail &&
          a.id !== linkedAccount?.id
      );
      if (duplicateEmail) {
        onToast(
          'error',
          `Email "${resolvedAccEmail}" sudah digunakan oleh akun lain (${duplicateEmail.name}).`
        );
        return;
      }

      if (cleanUsername) {
        const duplicateUser = accounts.find(
          (a) =>
            (a.username || '').trim().toLowerCase() === cleanUsername &&
            a.id !== linkedAccount?.id
        );
        if (duplicateUser) {
          onToast(
            'error',
            `Username "${cleanUsername}" sudah digunakan oleh akun lain (${duplicateUser.name}).`
          );
          return;
        }
      }

      accountPayload = {
        enabled: true,
        previousAccountId: linkedAccount?.id,
        email: rawEmailLower,
        username: cleanUsername,
        password: accountPassword || undefined,
        role: isProtectedBootstrapAccount ? 'Admin' : accountRole,
        status: isProtectedBootstrapAccount
          ? 'Aktif'
          : status === 'Nonaktif'
            ? 'Nonaktif'
            : 'Aktif',
      };
    }

    const cleanPos = position.trim();
    const cleanedTeachingSubjects = teachingSelectedSubjects.map((s) => s.trim()).filter(Boolean);
    const fallbackLabel =
      selectedSubjects.includes('Umum / Non-Mapel')
        ? 'Umum / Non-Mapel'
        : cleanPos === 'Guru BK'
        ? 'Bimbingan Konseling'
        : NON_TEACHING_POSITIONS.has(cleanPos)
        ? 'Umum / Non-Mapel'
        : '-';

    const finalSubjects =
      cleanedTeachingSubjects.length > 0
        ? cleanedTeachingSubjects
        : fallbackLabel === 'Bimbingan Konseling'
        ? ['Bimbingan Konseling']
        : [];

    const cleanedSubjectClasses = normalizeTeacherSubjectClasses(
      finalSubjects,
      subjectClassesMap
    );

    const resolvedSubject =
      finalSubjects.length > 0 ? finalSubjects.join(', ') : fallbackLabel;

    const newSubjectsCount = finalSubjects.filter(
      (subj) =>
        !isNonTeachingSubjectLabel(subj) &&
        !settings.masterSubjects.some((ms) => ms.trim().toLowerCase() === subj.toLowerCase())
    ).length;

    const totalAssignedClasses = Object.values(cleanedSubjectClasses).reduce(
      (acc, list) => acc + list.length,
      0
    );

    setSubmitting(true);
    try {
      const result = await onUpsertTeacher(
        {
          id: editingId ?? `tch-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          nip: nip.trim(),
          name: name.trim(),
          position: cleanPos,
          subject: resolvedSubject,
          subjects: finalSubjects,
          subjectClasses: cleanedSubjectClasses,
          email: email.trim(),
          phone: phone.trim(),
          gender,
          employmentStatus,
          status,
          address: address.trim(),
          photo: normalizePhotoInputUrl(photo),
        },
        accountPayload
      );

      if (result && !result.ok) {
        onToast('error', result.error || 'Gagal menyimpan data guru dan akun.');
        return;
      }

      const usernameNote =
        accountPayload?.username ? ` & akun @${accountPayload.username}` : accountPayload ? ' & akun login' : '';

      onToast(
        'success',
        editingId
          ? accountPayload
            ? `Data guru${usernameNote} berhasil diperbarui & siap digunakan.`
            : totalAssignedClasses > 0
            ? `Data guru diperbarui (${finalSubjects.length} mapel siap cetak).`
            : newSubjectsCount > 0
            ? `Data guru diperbarui & ${newSubjectsCount} mapel disinkronkan ke Master Mapel.`
            : 'Data guru berhasil diperbarui & tersinkronisasi.'
          : accountPayload
          ? `Data guru baru${usernameNote} berhasil ditambahkan & siap login.`
          : totalAssignedClasses > 0
          ? `Data guru ditambahkan (${finalSubjects.length} mapel & kelas diajar siap cetak).`
          : newSubjectsCount > 0
          ? `Data guru ditambahkan & ${newSubjectsCount} mapel disinkronkan ke Master Mapel.`
          : 'Data guru baru berhasil ditambahkan.'
      );
      clearTeacherFormDraft(draftStorageKey);
      resetForm();
      setFormModalOpen(false);
    } finally {
      setSubmitting(false);
    }
  };

  const handleEdit = (t: Teacher) => {
    if (!caps.canManageTeachers) {
      onToast('error', 'Hanya Admin yang dapat mengedit data guru.');
      return;
    }
    setEditingId(t.id);
    setNip(t.nip);
    setName(t.name);
    setPosition(t.position || '');
    setCustomPositionMode(false);
    const parsedSubjects = getTeacherSubjects(t);
    if (parsedSubjects.length > 0) {
      setSelectedSubjects(parsedSubjects);
      setSubjectClassesMap(normalizeTeacherSubjectClasses(parsedSubjects, t.subjectClasses));
    } else if (t.subject === 'Umum / Non-Mapel') {
      setSelectedSubjects(['Umum / Non-Mapel']);
      setSubjectClassesMap({});
    } else {
      setSelectedSubjects([]);
      setSubjectClassesMap({});
    }
    setCustomSubjectInput('');
    setCustomClassInputs({});
    setDraggedMasterSubjIdx(null);
    setDragOverMasterSubjIdx(null);
    setDraggedAssignedSubj(null);
    setDragOverAssignedSubj(null);
    setEmail(t.email);
    setPhone(t.phone);
    setGender(t.gender);
    setEmploymentStatus(t.employmentStatus);
    setStatus(t.status);
    setAddress(t.address);
    setPhoto(t.photo);

    const matchedAcc = findLinkedAccountForTeacher(accounts, t);
    setLinkedAccountId(matchedAcc?.id ?? null);
    setCreateAccount(Boolean(matchedAcc));
    setAccountUsername(matchedAcc?.username || '');
    setAccountPassword('');
    setShowAccountPassword(false);
    setAccountRole(matchedAcc?.role || mapPositionToDefaultRole(t.position || ''));
    setAccountRoleTouched(Boolean(matchedAcc));
    setFormModalOpen(true);
  };

  const handleDelete = (t: Teacher) => {
    if (!caps.canManageTeachers) {
      onToast('error', 'Hanya Admin yang dapat menghapus data guru.');
      return;
    }
    onConfirm({
      title: 'Hapus Data Guru',
      description: `Anda yakin ingin menghapus data guru "${t.name}"?`,
      confirmLabel: 'Hapus Guru',
      danger: true,
      onConfirm: () => {
        onDeleteTeacher(t.id);
        setSelectedIds((prev) => {
          const next = new Set(prev);
          next.delete(t.id);
          return next;
        });
        onToast('success', `Data guru ${t.name} dihapus.`);
      },
    });
  };

  const filteredTeachers = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return teachers
      .filter((t) => {
        if (statusFilter && statusFilter !== 'ALL' && t.status !== statusFilter) return false;
        if (q) {
          const assignmentSummary = formatTeacherAssignmentsSummary(t).toLowerCase();
          return (
            t.name.toLowerCase().includes(q) ||
            t.nip.toLowerCase().includes(q) ||
            t.subject.toLowerCase().includes(q) ||
            assignmentSummary.includes(q) ||
            t.position.toLowerCase().includes(q)
          );
        }
        return true;
      })
      .sort((a, b) => a.name.localeCompare(b.name));
  }, [teachers, statusFilter, searchQuery]);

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
      filteredTeachers.length > 0 &&
      filteredTeachers.every((t) => selectedIds.has(t.id))
    ) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(filteredTeachers.map((t) => t.id)));
    }
  };

  const handleBulkDelete = () => {
    if (selectedIds.size === 0) return;
    const count = selectedIds.size;
    onConfirm({
      title: 'Hapus Data Guru Terpilih',
      description: `Hapus ${count} data guru yang dipilih?`,
      confirmLabel: `Hapus ${count} Guru`,
      danger: true,
      onConfirm: () => {
        onDeleteTeachersBatch(Array.from(selectedIds));
        setSelectedIds(new Set());
        onToast('success', `${count} data guru berhasil dihapus.`);
      },
    });
  };

  const exportSourceTeachers = useMemo(() => {
    if (selectedIds.size > 0) {
      const chosen = filteredTeachers.filter((t) => selectedIds.has(t.id));
      if (chosen.length > 0) return chosen;
    }
    return filteredTeachers;
  }, [filteredTeachers, selectedIds]);

  const buildTeacherMatrix = () => {
    const headers = ['No', ...TEACHER_IMPORT_HEADERS, 'Kelas Diajar'];
    const rows = exportSourceTeachers.map((t, idx) => {
      const subjects = getTeacherSubjects(t);
      const classSummary =
        subjects.length > 0
          ? subjects
              .map((s) => {
                const cls = getTeacherClassesForSubject(t, s);
                return cls.length > 0 ? `${s}: ${cls.join(', ')}` : '';
              })
              .filter(Boolean)
              .join(' | ') || '-'
          : '-';
      return [
        idx + 1,
        t.nip || '-',
        t.name,
        t.gender,
        t.position,
        t.subject,
        t.employmentStatus,
        t.status,
        t.email || '-',
        t.phone || '-',
        t.address || '-',
        classSummary,
      ];
    });
    return { headers, rows };
  };

  const handleDownloadTemplate = () => {
    exportRowsToXlsx(
      'Template Guru',
      [...TEACHER_IMPORT_HEADERS, 'Link Foto', 'Kelas Diajar'],
      [
        [
          '19870615 201402 1 002',
          'Drs. Bambang Sutrisno, M.Pd.',
          'L',
          'Guru Mata Pelajaran',
          'Matematika, Fisika',
          'PNS',
          'Aktif',
          'bambang@sekolah.sch.id',
          '081234567800',
          'Jl. Kartini No. 12, Kudus',
          '',
          'Matematika: X-A, X-B | Fisika: XI-IPA 1',
        ],
      ],
      'Template_Impor_Guru_E-Guru.xlsx'
    );
    onToast('success', 'Template Excel (.xlsx) Data Guru berhasil diunduh.');
  };

  const parseRowsToTeachers = (rawRows: string[][]): Omit<Teacher, 'id'>[] => {
    const result: Omit<Teacher, 'id'>[] = [];
    rawRows.forEach((cols, index) => {
      if (cols.length < 2) return;
      const clean = (i: number) => String(cols[i] ?? '').trim();
      if (index === 0 && (clean(0).toLowerCase() === 'nip' || clean(1).toLowerCase().includes('nama'))) {
        return;
      }
      const tName = clean(1) || clean(0);
      if (!tName) return;
      const rawEmp = clean(5);
      const validEmp: TeacherEmploymentStatus = EMPLOYMENT_TYPES.includes(
        rawEmp as TeacherEmploymentStatus
      )
        ? (rawEmp as TeacherEmploymentStatus)
        : 'PNS';
      const rawStatus = clean(6);
      const validStatus: 'Aktif' | 'Cuti' | 'Nonaktif' =
        rawStatus === 'Cuti' || rawStatus === 'Nonaktif' ? rawStatus : 'Aktif';

      const rawSubjectStr = clean(4) || '-';
      const parsedSubjects = getTeacherSubjects({ subject: rawSubjectStr });
      const rawClassesCol = clean(11);
      const parsedMap: Record<string, string[]> = {};
      if (rawClassesCol && rawClassesCol !== '-') {
        rawClassesCol.split(/[|;]+/).forEach((seg) => {
          const colonIdx = seg.indexOf(':');
          if (colonIdx > 0) {
            const sName = seg.slice(0, colonIdx).trim();
            const cList = seg
              .slice(colonIdx + 1)
              .split(',')
              .map((c) => c.trim())
              .filter(Boolean);
            if (sName) parsedMap[sName] = cList;
          } else if (parsedSubjects.length > 0) {
            const cList = seg
              .split(',')
              .map((c) => c.trim())
              .filter(Boolean);
            parsedSubjects.forEach((s) => {
              parsedMap[s] = cList;
            });
          }
        });
      }

      const cleanSubjects = parsedSubjects.length > 0 ? parsedSubjects : [];
      const cleanMap = normalizeTeacherSubjectClasses(cleanSubjects, parsedMap);

      result.push({
        nip: clean(0),
        name: tName,
        gender: clean(2).toUpperCase().startsWith('P') ? 'P' : 'L',
        position: clean(3) || 'Guru Mata Pelajaran',
        subject: cleanSubjects.length > 0 ? cleanSubjects.join(', ') : rawSubjectStr,
        subjects: cleanSubjects,
        subjectClasses: cleanMap,
        employmentStatus: validEmp,
        status: validStatus,
        email: clean(7),
        phone: clean(8),
        address: clean(9),
        photo: normalizePhotoInputUrl(clean(10)),
      });
    });
    return result;
  };

  const handleImportPaste = () => {
    const lines = pasteText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (lines.length === 0) {
      onToast('error', 'Tempelkan baris data guru terlebih dahulu.');
      return;
    }
    const matrix = lines.map((l) => (l.includes('\t') ? l.split('\t') : l.includes(';') ? l.split(';') : l.split(',')));
    const parsed = parseRowsToTeachers(matrix);
    if (parsed.length === 0) {
      onToast('error', 'Format data guru tidak valid.');
      return;
    }
    onConfirm({
      title: 'Simpan Data Impor Guru?',
      description: `Ditemukan ${parsed.length} data guru siap disimpan ke database. Apakah Anda ingin menyimpan data impor ini sekarang?`,
      confirmLabel: 'Ya, Simpan Data',
      onConfirm: () => {
        const stats = onImportTeachersBatch(parsed);
        setPasteText('');
        setImportModalOpen(false);
        onToast('success', `Impor selesai: ${stats.added} ditambah, ${stats.updated} diperbarui.`);
      },
      onCancel: () => {
        onToast('info', 'Impor data guru dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<string[]>(ws, { header: 1, defval: '' }).map(
        (row, rIdx) => {
          const nextRow = [...row];
          const photoCellAddr = XLSX.utils.encode_cell({ r: rIdx, c: 10 });
          const photoCell = ws[photoCellAddr] as XLSX.CellObject | undefined;
          const rawVal = String(nextRow[10] ?? '').trim();
          if (photoCell?.l?.Target && !/^https?:\/\//i.test(rawVal)) {
            nextRow[10] = photoCell.l.Target;
          }
          return nextRow;
        }
      );
      const parsed = parseRowsToTeachers(rows);
      if (parsed.length === 0) {
        onToast('error', 'Tidak ditemukan baris guru valid di file.');
        return;
      }
      onConfirm({
        title: 'Simpan Data Impor Guru?',
        description: `File "${file.name}" berisi ${parsed.length} data guru valid. Apakah Anda ingin menyimpan data impor ini ke database?`,
        confirmLabel: 'Ya, Simpan Data',
        onConfirm: () => {
          const stats = onImportTeachersBatch(parsed);
          setImportModalOpen(false);
          onToast('success', `Impor "${file.name}": ${stats.added} ditambah, ${stats.updated} diperbarui.`);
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
      {!caps.canManageTeachers && (
        <div className="px-4 py-3 rounded-xl border bg-slate-50 border-slate-200 text-slate-700 text-xs sm:text-sm">
          <strong>Mode Supervisi Kepala Sekolah (Baca-Saja):</strong> Anda dapat melihat, mengekspor, serta membuka laporan siap cetak per guru. Penambahan, pengeditan, dan penghapusan direktori guru dikelola Admin.
        </div>
      )}

      {/* Horizontal Sub-Menu & Action Bar */}
      <nav
        aria-label="Sub-menu Manajemen Data Guru"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex flex-col sm:flex-row sm:flex-wrap sm:items-center sm:justify-between gap-2"
      >
        <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar pb-0.5 sm:pb-0">
          <span className="px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 text-white shadow-xs text-xs sm:text-sm font-semibold inline-flex items-center gap-2 whitespace-nowrap shrink-0">
            <UserCheck className="w-4 h-4 shrink-0" />
            <span>Daftar Guru Terdaftar</span>
            <span className="px-1.5 py-0.5 rounded bg-white/20 text-white text-[11px] font-bold tabular-nums">
              {teachers.length}
            </span>
          </span>
          {caps.canManageTeachers &&
            onSyncFromAccounts &&
            (accounts.length > 0 || db.schedules.length > 0 || teachers.length > 0) && (
              <button
                type="button"
                onClick={handleSyncFromAccounts}
                className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
                title="Sinkronkan Data Guru dengan Manajemen Akun, Jadwal Mengajar, Master Mapel, dan Master Kelas"
              >
                <RefreshCw className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>Sinkronkan Data Guru</span>
              </button>
            )}
          {caps.canManageTeachers && (
            <button
              type="button"
              onClick={() => setImportModalOpen(true)}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>Impor Massal Data Guru</span>
            </button>
          )}
        </div>
        {caps.canManageTeachers && (
          <button
            type="button"
            onClick={() => {
              resetForm(true);
              setFormModalOpen(true);
            }}
            className="app-pressable w-full sm:w-auto px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 shadow-xs"
          >
            <Plus className="w-4 h-4 shrink-0" />
            <span>Tambah Data Guru</span>
          </button>
        )}
      </nav>

      {/* Tabel Data Guru */}
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
          <div className="flex flex-col sm:flex-row sm:items-end sm:justify-between gap-3">
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Daftar Guru Terdaftar ({filteredTeachers.length})
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Pilih guru untuk hapus massal, ekspor XLSX/XLS/Word/PDF, atau cetak resmi
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full sm:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="tch-filter-status" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Status Guru
                </label>
                <select
                  id="tch-filter-status"
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value)}
                  aria-label="Filter status guru"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Status--</option>
                  <option value="ALL">Semua Status</option>
                  <option value="Aktif">Aktif</option>
                  <option value="Cuti">Cuti</option>
                  <option value="Nonaktif">Nonaktif</option>
                </select>
              </div>

              <div className="w-full sm:w-auto">
                <label htmlFor="tch-filter-search" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Cari Guru
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    id="tch-filter-search"
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari nama / NIP / mapel..."
                    className="pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 w-full sm:w-56"
                  />
                </div>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span className="text-xs text-slate-500">
              {selectedIds.size > 0
                ? `${selectedIds.size} guru dipilih`
                : 'Centang baris untuk ekspor selektif / hapus massal'}
            </span>
            <TableExportToolbar
              selectedCount={selectedIds.size}
              onDeleteSelected={caps.canManageTeachers ? handleBulkDelete : undefined}
              onDownloadTemplate={caps.canManageTeachers ? handleDownloadTemplate : undefined}
              onExportXlsx={() => {
                const { headers, rows } = buildTeacherMatrix();
                exportRowsToXlsx('Data Guru', headers, rows, `Data_Guru_E-Guru_${getTodayISO()}.xlsx`);
                onToast('success', 'Data guru berhasil diekspor ke XLSX.');
              }}
              onExportXls={() => {
                const { headers, rows } = buildTeacherMatrix();
                exportRowsToXls('Data Guru', headers, rows, `Data_Guru_E-Guru_${getTodayISO()}.xls`);
                onToast('success', 'Data guru berhasil diekspor ke XLS.');
              }}
              onExportWord={(cfg) => {
                const { headers, rows } = buildTeacherMatrix();
                exportDatasetToWordDoc({
                  db,
                  title: 'DAFTAR PENDIDIK & TENAGA KEPENDIDIKAN',
                  subtitle: `${settings.schoolName} · Total ${exportSourceTeachers.length} Guru`,
                  headers,
                  rows,
                  filename: `Data_Guru_E-Guru_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Data Guru diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildTeacherMatrix();
                exportDatasetToPdf({
                  db,
                  title: 'DAFTAR PENDIDIK & TENAGA KEPENDIDIKAN',
                  subtitle: `${settings.schoolName} · Total ${exportSourceTeachers.length} Guru`,
                  headers,
                  rows,
                  filename: `Data_Guru_E-Guru_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Data Guru diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildTeacherMatrix();
                printDatasetExact({
                  db,
                  title: 'DAFTAR PENDIDIK & TENAGA KEPENDIDIKAN',
                  subtitle: `${settings.schoolName} · Total ${exportSourceTeachers.length} Guru`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak data guru...');
              }}
            />
          </div>
        </div>

        {/* Mobile Card View Daftar Guru (< 768px) */}
        <div className="md:hidden">
          {filteredTeachers.length === 0 ? (
            <div className="px-4 py-10 text-center text-sm text-slate-500">
              <p>Belum ada data guru yang sesuai filter.</p>
              {caps.canManageTeachers &&
                teachers.length === 0 &&
                onSyncFromAccounts &&
                (accounts.length > 0 || db.schedules.length > 0) && (
                  <button
                    type="button"
                    onClick={handleSyncFromAccounts}
                    className="app-pressable min-h-[44px] mt-3 px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    <span>Sinkronkan Data Guru ({accounts.length} Akun)</span>
                  </button>
                )}
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                  <input
                    type="checkbox"
                    checked={
                      filteredTeachers.length > 0 &&
                      filteredTeachers.every((t) => selectedIds.has(t.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua guru"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                  />
                  <span>Pilih semua ({filteredTeachers.length} guru)</span>
                </label>
              </div>
              {filteredTeachers.map((t, idx) => {
                const checked = selectedIds.has(t.id);
                const subjs = getTeacherSubjects(t);
                const isSubjExpanded = expandedSubjectTeacherIds.has(t.id);
                const visibleSubjs = isSubjExpanded ? subjs : subjs.slice(0, 2);
                const hiddenSubjCount = Math.max(0, subjs.length - visibleSubjs.length);
                return (
                  <div
                    key={t.id}
                    className={`p-4 space-y-2.5 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                  >
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="flex items-start gap-2.5 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(t.id)}
                          aria-label={`Pilih ${t.name}`}
                          className="mt-2 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                        />
                        <PersonAvatar
                          src={t.photo}
                          fallbackSrc={getTeacherDummyPhoto(t.gender, t.position)}
                          alt={t.name}
                          className="w-10 h-10 rounded-full object-cover object-top border border-slate-200 bg-slate-100 shrink-0"
                        />
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="text-sm font-bold text-slate-900 leading-snug">
                              {idx + 1}. {t.name}
                            </span>
                            <span className="text-[10px] font-bold text-slate-500 bg-slate-100 px-1.5 py-0.5 rounded shrink-0">
                              {t.gender}
                            </span>
                          </div>
                          <p className="font-mono-tabular text-[11px] text-slate-500 mt-0.5">
                            {t.nip ? `NIP. ${t.nip}` : 'NIP. -'}
                          </p>
                          <p className="text-xs text-slate-700 font-medium mt-0.5">
                            {t.position || '-'} · {t.employmentStatus}
                          </p>
                        </div>
                      </div>
                      <span
                        className={`px-2 py-0.5 rounded text-[11px] font-bold shrink-0 ${
                          t.status === 'Aktif'
                            ? 'bg-emerald-50 text-emerald-700'
                            : t.status === 'Cuti'
                            ? 'bg-amber-50 text-amber-700'
                            : 'bg-rose-50 text-rose-700'
                        }`}
                      >
                        {t.status}
                      </span>
                    </div>

                    <div className="pl-6 space-y-1 text-xs">
                      {subjs.length === 0 ? (
                        <span className="text-slate-600">{t.subject || '-'}</span>
                      ) : (
                        <div className="space-y-1">
                          {visibleSubjs.map((subj) => {
                            const clsList = getTeacherClassesForSubject(t, subj);
                            const compacted = compactClassList(clsList);
                            const formattedCompact = compacted
                              ? compacted
                                  .split(', ')
                                  .map((tok) => {
                                    const matchedOrig = clsList.find(
                                      (c) => c.trim().toLowerCase() === tok.trim().toLowerCase()
                                    );
                                    return matchedOrig
                                      ? formatSpecialClassTag(
                                          matchedOrig,
                                          settings.specialClassMemberships
                                        )
                                      : tok;
                                  })
                                  .join(', ')
                              : '';
                            return (
                              <div key={subj} className="text-[11px] leading-snug">
                                <span className="font-semibold text-slate-800">{subj}</span>
                                {formattedCompact && (
                                  <span className="text-indigo-700"> · {formattedCompact}</span>
                                )}
                              </div>
                            );
                          })}
                          {hiddenSubjCount > 0 && (
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedSubjectTeacherIds((prev) => {
                                  const next = new Set(prev);
                                  next.add(t.id);
                                  return next;
                                })
                              }
                              className="text-[11px] font-semibold text-indigo-600 hover:underline py-0.5"
                            >
                              +{hiddenSubjCount} mapel lainnya
                            </button>
                          )}
                          {isSubjExpanded && subjs.length > 2 && (
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedSubjectTeacherIds((prev) => {
                                  const next = new Set(prev);
                                  next.delete(t.id);
                                  return next;
                                })
                              }
                              className="text-[11px] font-semibold text-slate-500 hover:underline py-0.5"
                            >
                              Ringkas
                            </button>
                          )}
                        </div>
                      )}
                      {(t.email || t.phone) && (
                        <p className="text-[11px] text-slate-500 truncate pt-0.5">
                          {t.email || '-'} {t.phone ? `· ${t.phone}` : ''}
                        </p>
                      )}
                    </div>

                    {(onOpenPrintForTeacher || caps.canManageTeachers) && (
                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        {onOpenPrintForTeacher && (
                          <button
                            type="button"
                            onClick={() => onOpenPrintForTeacher(t)}
                            className="app-pressable flex-1 min-w-[90px] min-h-[44px] px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 inline-flex items-center justify-center gap-1.5"
                          >
                            <Printer className="w-3.5 h-3.5" />
                            <span>Cetak</span>
                          </button>
                        )}
                        {caps.canManageTeachers && (
                          <>
                            <button
                              type="button"
                              onClick={() => handleEdit(t)}
                              className="app-pressable flex-1 min-w-[85px] min-h-[44px] px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDelete(t)}
                              className="app-pressable min-h-[44px] px-3.5 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center justify-center gap-1.5"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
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
        <div className="hidden md:block overflow-x-auto max-h-[460px] table-scroll">
          <table className="w-full text-left border-collapse text-sm">
            <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
              <tr>
                <th className="px-2.5 py-2.5 w-9 text-center">
                  <input
                    type="checkbox"
                    checked={
                      filteredTeachers.length > 0 &&
                      filteredTeachers.every((t) => selectedIds.has(t.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua guru"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                </th>
                <th className="px-2 py-2.5 w-9 text-center">No</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Guru &amp; NIP</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Jabatan &amp; Status</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Mata Pelajaran</th>
                <th className="px-3 py-2.5 whitespace-nowrap">Kontak</th>
                <th className="px-3 py-2.5 whitespace-nowrap text-right">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredTeachers.length === 0 ? (
                <tr>
                  <td colSpan={7} className="px-4 py-10 text-center text-sm text-slate-500">
                    <p>Belum ada data guru yang sesuai filter.</p>
                    {caps.canManageTeachers &&
                      teachers.length === 0 &&
                      onSyncFromAccounts &&
                      (accounts.length > 0 || db.schedules.length > 0) && (
                        <button
                          type="button"
                          onClick={handleSyncFromAccounts}
                          className="mt-3 px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs font-semibold inline-flex items-center gap-1.5"
                        >
                          <RefreshCw className="w-3.5 h-3.5" />
                          <span>Sinkronkan Data Guru ({accounts.length} Akun)</span>
                        </button>
                      )}
                  </td>
                </tr>
              ) : (
                filteredTeachers.map((t, idx) => {
                  const checked = selectedIds.has(t.id);
                  const subjs = getTeacherSubjects(t);
                  const isSubjExpanded = expandedSubjectTeacherIds.has(t.id);
                  const visibleSubjs = isSubjExpanded ? subjs : subjs.slice(0, 2);
                  const hiddenSubjCount = Math.max(0, subjs.length - visibleSubjs.length);
                  const fullAssignmentTooltip = formatTeacherAssignmentsSummary(
                    t,
                    settings.specialClassMemberships
                  );
                  return (
                    <tr
                      key={t.id}
                      className={`hover:bg-slate-50/80 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                    >
                      <td className="px-2.5 py-2 text-center align-top pt-2.5">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(t.id)}
                          aria-label={`Pilih ${t.name}`}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                        />
                      </td>
                      <td className="px-2 py-2 text-center text-xs text-slate-500 tabular-nums align-top pt-2.5">
                        {idx + 1}
                      </td>
                      <td className="px-3 py-2 align-top">
                        <div className="flex items-center gap-2.5 min-w-[180px]">
                          <PersonAvatar
                            src={t.photo}
                            fallbackSrc={getTeacherDummyPhoto(t.gender, t.position)}
                            alt={t.name}
                            className="w-8 h-8 rounded-full object-cover object-top border border-slate-200 bg-slate-100 shrink-0"
                          />
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5">
                              <span className="font-semibold text-slate-900 text-xs sm:text-sm truncate max-w-[190px]" title={t.name}>
                                {t.name}
                              </span>
                              <span className="text-[10px] font-bold text-slate-500 bg-slate-100 px-1 rounded shrink-0">
                                {t.gender}
                              </span>
                            </div>
                            <div className="font-mono-tabular text-[11px] text-slate-500">
                              {t.nip ? `NIP. ${t.nip}` : 'NIP. -'}
                            </div>
                          </div>
                        </div>
                      </td>
                      <td className="px-3 py-2 text-xs align-top">
                        <div className="font-medium text-slate-800 max-w-[165px] leading-snug">
                          {t.position || '-'}
                        </div>
                        <div className="mt-0.5 flex items-center gap-1.5 text-[11px]">
                          <span className="text-slate-500">{t.employmentStatus}</span>
                          <span className="text-slate-300">·</span>
                          <span
                            className={`font-semibold ${
                              t.status === 'Aktif'
                                ? 'text-emerald-700'
                                : t.status === 'Cuti'
                                ? 'text-amber-700'
                                : 'text-rose-700'
                            }`}
                          >
                            {t.status}
                          </span>
                        </div>
                      </td>
                      <td className="px-3 py-2 text-xs align-top max-w-[260px]" title={fullAssignmentTooltip}>
                        {subjs.length === 0 ? (
                          <span className="text-slate-600">{t.subject || '-'}</span>
                        ) : (
                          <div className="space-y-0.5">
                            {visibleSubjs.map((subj) => {
                              const clsList = getTeacherClassesForSubject(t, subj);
                              const compacted = compactClassList(clsList);
                              const formattedCompact = compacted
                                ? compacted
                                    .split(', ')
                                    .map((tok) => {
                                      const matchedOrig = clsList.find(
                                        (c) => c.trim().toLowerCase() === tok.trim().toLowerCase()
                                      );
                                      return matchedOrig
                                        ? formatSpecialClassTag(
                                            matchedOrig,
                                            settings.specialClassMemberships
                                          )
                                        : tok;
                                    })
                                    .join(', ')
                                : '';
                              return (
                                <div key={subj} className="leading-snug text-[11px]">
                                  <span className="font-semibold text-slate-800">{subj}</span>
                                  {formattedCompact && (
                                    <span className="text-indigo-700"> · {formattedCompact}</span>
                                  )}
                                </div>
                              );
                            })}
                            {hiddenSubjCount > 0 && (
                              <button
                                type="button"
                                onClick={() =>
                                  setExpandedSubjectTeacherIds((prev) => {
                                    const next = new Set(prev);
                                    next.add(t.id);
                                    return next;
                                  })
                                }
                                className="text-[10px] font-semibold text-indigo-600 hover:text-indigo-800 hover:underline"
                              >
                                +{hiddenSubjCount} mapel lainnya
                              </button>
                            )}
                            {isSubjExpanded && subjs.length > 2 && (
                              <button
                                type="button"
                                onClick={() =>
                                  setExpandedSubjectTeacherIds((prev) => {
                                    const next = new Set(prev);
                                    next.delete(t.id);
                                    return next;
                                  })
                                }
                                className="text-[10px] font-semibold text-slate-500 hover:text-slate-700 hover:underline"
                              >
                                Ringkas
                              </button>
                            )}
                          </div>
                        )}
                      </td>
                      <td className="px-3 py-2 text-xs align-top max-w-[175px]">
                        <p className="text-slate-700 truncate" title={t.email || '-'}>
                          {t.email || '-'}
                        </p>
                        <p className="text-slate-500 font-mono-tabular text-[11px] truncate">
                          {t.phone || '-'}
                        </p>
                        {(() => {
                          const rowAccount = findLinkedAccountForTeacher(accounts, t);
                          if (!rowAccount) return null;
                          return rowAccount.username ? (
                            <p
                              className="text-[11px] font-mono-tabular font-semibold text-indigo-700 truncate mt-0.5"
                              title={`Akun aktif: @${rowAccount.username} (${rowAccount.role})`}
                            >
                              @{rowAccount.username}
                            </p>
                          ) : (
                            <p className="text-[11px] text-emerald-700 truncate mt-0.5">
                              Akun {rowAccount.role}
                            </p>
                          );
                        })()}
                      </td>
                      <td className="px-2.5 py-2 whitespace-nowrap text-right align-top">
                        <div className="inline-flex items-center gap-1">
                          {onOpenPrintForTeacher && (
                            <button
                              type="button"
                              onClick={() => onOpenPrintForTeacher(t)}
                              title="Buka Pusat Laporan Resmi siap cetak sesuai mapel & kelas guru ini"
                              className="px-2 py-1 rounded-md border border-indigo-200 bg-indigo-50 text-[11px] font-semibold text-indigo-700 hover:bg-indigo-100 inline-flex items-center gap-1"
                            >
                              <Printer className="w-3 h-3" />
                              Cetak
                            </button>
                          )}
                          {caps.canManageTeachers && (
                            <>
                              <button
                                type="button"
                                onClick={() => handleEdit(t)}
                                title="Edit data guru"
                                className="px-2 py-1 rounded-md border border-slate-200 text-[11px] font-medium text-slate-700 hover:bg-slate-100 inline-flex items-center gap-1"
                              >
                                <Pencil className="w-3 h-3" />
                                Edit
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDelete(t)}
                                title="Hapus data guru"
                                className="px-2 py-1 rounded-md border border-rose-200 text-[11px] font-medium text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center gap-1"
                              >
                                <Trash2 className="w-3 h-3" />
                                Hapus
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </section>

      <FormModal
        open={formModalOpen}
        title={editingId ? 'Edit Data Guru' : 'Tambah Data Guru'}
        subtitle="Direktori pendidik, penugasan mapel/kelas, serta pembuatan akun login portal"
        maxWidthClass="max-w-4xl"
        onClose={() => {
          clearTeacherFormDraft(draftStorageKey);
          setFormModalOpen(false);
          resetForm();
        }}
      >
        <form onSubmit={handleSubmit} className="p-4 sm:p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label htmlFor="tch-nip" className="block text-xs font-semibold text-slate-700 mb-1.5">
                NIP / NUPTK
              </label>
              <input
                id="tch-nip"
                type="text"
                value={nip}
                onChange={(e) => setNip(e.target.value)}
                placeholder="19890418 201502 1 003"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div className="sm:col-span-2">
              <label htmlFor="tch-name" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Nama Lengkap & Gelar <span className="text-rose-600">*</span>
              </label>
              <input
                id="tch-name"
                type="text"
                value={name}
                onChange={(e) => setName(e.target.value)}
                placeholder="Contoh: Dra. Siti Aminah, M.Pd."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="tch-gender" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Jenis Kelamin
              </label>
              <select
                id="tch-gender"
                value={gender}
                onChange={(e) => setGender(e.target.value as 'L' | 'P' | '')}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Jenis Kelamin--</option>
                <option value="L">Laki-laki (L)</option>
                <option value="P">Perempuan (P)</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label htmlFor="tch-pos" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Jabatan / Tugas Tambahan <span className="text-rose-600">*</span>
              </label>
              {customPositionMode ? (
                <div className="flex items-center gap-1.5">
                  <input
                    id="tch-pos"
                    type="text"
                    value={position}
                    onChange={(e) => {
                      const val = e.target.value;
                      setPosition(val);
                      if (!accountRoleTouched && !linkedAccount) {
                        setAccountRole(mapPositionToDefaultRole(val));
                      }
                    }}
                    placeholder="Ketik jabatan lainnya..."
                    autoFocus
                    className="flex-1 min-w-0 px-3 py-2 text-sm border border-indigo-300 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      setCustomPositionMode(false);
                      if (!positionOptions.includes(position.trim())) {
                        setPosition('');
                      }
                    }}
                    className="px-2.5 py-2 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-medium text-slate-600 shrink-0"
                    title="Kembali pilih dari daftar jabatan"
                  >
                    Daftar
                  </button>
                </div>
              ) : (
                <select
                  id="tch-pos"
                  value={position}
                  onChange={(e) => handlePositionSelectChange(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Jabatan / Tugas--</option>
                  {positionOptions.map((pos) => (
                    <option key={pos} value={pos}>
                      {pos}
                    </option>
                  ))}
                  <option value="__CUSTOM__">+ Ketik Jabatan Lainnya...</option>
                </select>
              )}
            </div>

            <div>
              <label htmlFor="tch-emp" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Status Kepegawaian
              </label>
              <select
                id="tch-emp"
                value={employmentStatus}
                onChange={(e) => setEmploymentStatus(e.target.value as TeacherEmploymentStatus | '')}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Kepegawaian--</option>
                {EMPLOYMENT_TYPES.map((t) => (
                  <option key={t} value={t}>
                    {t}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="tch-status" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Status Aktif
              </label>
              <select
                id="tch-status"
                value={status}
                onChange={(e) => setStatus(e.target.value as 'Aktif' | 'Cuti' | 'Nonaktif' | '')}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Status--</option>
                <option value="Aktif">Aktif</option>
                <option value="Cuti">Cuti</option>
                <option value="Nonaktif">Nonaktif</option>
              </select>
            </div>
          </div>

          {/* Mata Pelajaran Diampu (Multi-Select — Semua Mapel Tampil & Sinkron Master + Drag-Drop Posisi) */}
          <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-3.5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-bold text-slate-900">
                    Mata Pelajaran Diampu (Multi-Select)
                  </span>
                  <span className="text-[11px] font-semibold px-2 py-0.5 rounded border border-indigo-200 bg-indigo-50 text-indigo-700">
                    {selectedSubjects.length > 0
                      ? `${selectedSubjects.length} dipilih`
                      : 'Belum dipilih'}
                  </span>
                  <span className="text-[11px] text-slate-500">
                    · {formSubjectOptions.length} mapel sinkron Master
                  </span>
                </div>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  Semua mata pelajaran dari Master Mata Pelajaran ditampilkan. Centang untuk memilih, atau seret (drag &amp; drop) kartu untuk mengatur posisi urutannya.
                </p>
              </div>
              <div className="flex items-center gap-3 text-xs shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    setSelectedSubjects(
                      formSubjectOptions.filter((s) => !isNonTeachingSubjectLabel(s))
                    )
                  }
                  className="font-semibold text-indigo-600 hover:underline"
                >
                  Pilih Semua
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedSubjects([])}
                  className="font-medium text-slate-500 hover:text-slate-800"
                >
                  Kosongkan
                </button>
              </div>
            </div>

            {formSubjectOptions.length === 0 ? (
              <p className="text-xs text-slate-500 py-2">
                Belum ada mata pelajaran pada Master Mata Pelajaran. Tambahkan mapel baru di bawah ini.
              </p>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-2">
                {formSubjectOptions.map((subj, idx) => {
                  const isChecked = selectedSubjects.some(
                    (s) => s.toLowerCase() === subj.toLowerCase()
                  );
                  const isDragging = draggedMasterSubjIdx === idx;
                  const isDragTarget =
                    dragOverMasterSubjIdx === idx &&
                    draggedMasterSubjIdx !== null &&
                    draggedMasterSubjIdx !== idx;
                  return (
                    <div
                      key={subj}
                      draggable={formSubjectOptions.length > 1}
                      onDragStart={(e) => {
                        setDraggedMasterSubjIdx(idx);
                        setDragOverMasterSubjIdx(idx);
                        e.dataTransfer.effectAllowed = 'move';
                        e.dataTransfer.setData('text/plain', subj);
                      }}
                      onDragOver={(e) => {
                        if (draggedMasterSubjIdx === null) return;
                        e.preventDefault();
                        e.dataTransfer.dropEffect = 'move';
                        if (dragOverMasterSubjIdx !== idx) {
                          setDragOverMasterSubjIdx(idx);
                        }
                      }}
                      onDrop={(e) => {
                        e.preventDefault();
                        if (draggedMasterSubjIdx !== null) {
                          handleReorderMasterSubjectOption(draggedMasterSubjIdx, idx);
                        }
                      }}
                      onDragEnd={() => {
                        setDraggedMasterSubjIdx(null);
                        setDragOverMasterSubjIdx(null);
                      }}
                      className={`flex items-center gap-1.5 px-2.5 py-2 min-h-[42px] sm:min-h-0 rounded-lg border text-xs transition-all select-none ${
                        isDragging
                          ? 'opacity-45 border-indigo-400 bg-indigo-50/70'
                          : isDragTarget
                          ? 'ring-2 ring-indigo-500 border-indigo-400 bg-indigo-50'
                          : isChecked
                          ? 'bg-indigo-50 border-indigo-400 text-indigo-950 font-semibold shadow-2xs'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {formSubjectOptions.length > 1 && (
                        <span
                          className="text-slate-400 hover:text-indigo-600 cursor-grab active:cursor-grabbing shrink-0"
                          title="Seret untuk mengatur posisi urutan mapel"
                        >
                          <GripVertical className="w-3.5 h-3.5" />
                        </span>
                      )}
                      <span className="text-[10px] font-mono-tabular text-slate-400 shrink-0 w-4">
                        {idx + 1}.
                      </span>
                      <label className="flex items-center gap-2 flex-1 min-w-0 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={() => toggleSubjectSelection(subj)}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 shrink-0"
                        />
                        <span className="truncate">{subj}</span>
                      </label>
                    </div>
                  );
                })}
              </div>
            )}

            <div className="pt-2 border-t border-slate-200/80 flex flex-col sm:flex-row sm:items-center gap-2">
              <input
                id="tch-subj"
                type="text"
                value={customSubjectInput}
                onChange={(e) => setCustomSubjectInput(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleAddCustomSubject();
                  }
                }}
                placeholder="+ Ketik nama mata pelajaran baru (otomatis tersimpan ke Master Mapel)..."
                className="w-full sm:flex-1 min-w-0 px-3 py-2 sm:py-1.5 text-xs border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600"
              />
              <button
                type="button"
                onClick={handleAddCustomSubject}
                className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold shrink-0 inline-flex items-center justify-center gap-1"
              >
                <Plus className="w-3.5 h-3.5" />
                Tambah Mapel
              </button>
            </div>
          </div>

          {teachingSelectedSubjects.length > 0 && (
            <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <BookOpen className="w-4 h-4 text-indigo-600 shrink-0" />
                  <div>
                    <p className="text-xs font-bold text-slate-900">
                      Kelas yang Diajar per Mata Pelajaran ({teachingSelectedSubjects.length} Mapel)
                    </p>
                    <p className="text-[11px] text-slate-500">
                      Pilih kelas untuk setiap mata pelajaran yang diampu agar laporan langsung siap cetak · Seret kartu mapel untuk atur prioritas urutan guru
                    </p>
                  </div>
                </div>
              </div>

              <div className="space-y-2.5">
                {teachingSelectedSubjects.map((subj, sIdx) => {
                  const selectedCls = subjectClassesMap[subj] || [];
                  const isCardDragging = draggedAssignedSubj === subj;
                  const isCardDragTarget =
                    dragOverAssignedSubj === subj &&
                    draggedAssignedSubj !== null &&
                    draggedAssignedSubj !== subj;
                  return (
                    <div
                      key={subj}
                      draggable={teachingSelectedSubjects.length > 1}
                      onDragStart={(e) => {
                        setDraggedAssignedSubj(subj);
                        setDragOverAssignedSubj(subj);
                        e.dataTransfer.effectAllowed = 'move';
                        e.dataTransfer.setData('text/plain', subj);
                      }}
                      onDragOver={(e) => {
                        if (!draggedAssignedSubj) return;
                        e.preventDefault();
                        e.dataTransfer.dropEffect = 'move';
                        if (dragOverAssignedSubj !== subj) {
                          setDragOverAssignedSubj(subj);
                        }
                      }}
                      onDrop={(e) => {
                        e.preventDefault();
                        if (draggedAssignedSubj) {
                          handleReorderAssignedSubject(draggedAssignedSubj, subj);
                        }
                      }}
                      onDragEnd={() => {
                        setDraggedAssignedSubj(null);
                        setDragOverAssignedSubj(null);
                      }}
                      className={`rounded-lg border bg-white p-3 space-y-2.5 transition-all ${
                        isCardDragging
                          ? 'opacity-50 border-indigo-400'
                          : isCardDragTarget
                          ? 'ring-2 ring-indigo-500 border-indigo-400 bg-indigo-50/40'
                          : 'border-slate-200'
                      }`}
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex flex-wrap items-center gap-2">
                          {teachingSelectedSubjects.length > 1 && (
                            <span
                              className="text-slate-400 hover:text-indigo-600 cursor-grab active:cursor-grabbing shrink-0"
                              title="Seret untuk mengubah urutan mapel guru ini"
                            >
                              <GripVertical className="w-4 h-4" />
                            </span>
                          )}
                          <span className="text-[10px] font-mono-tabular font-bold px-1.5 py-0.5 rounded bg-slate-100 text-slate-600">
                            #{sIdx + 1}
                          </span>
                          <span className="text-xs font-bold text-slate-900">{subj}</span>
                          <span className="text-[11px] font-semibold px-2 py-0.5 rounded border border-indigo-200 bg-indigo-50 text-indigo-700">
                            {selectedCls.length > 0
                              ? `${selectedCls.length} Kelas: ${selectedCls.join(', ')}`
                              : 'Belum pilih kelas'}
                          </span>
                        </div>

                        <div className="flex flex-wrap items-center gap-2 text-[11px]">
                          {classLevelGroups.map(([prefix, groupCls]) => {
                            const allSelected = groupCls.every((c) => selectedCls.includes(c));
                            return (
                              <button
                                key={prefix}
                                type="button"
                                onClick={() => toggleClassGroupForSubject(subj, groupCls)}
                                className={`px-2 py-0.5 rounded border font-semibold transition-colors ${
                                  allSelected
                                    ? 'bg-indigo-600 text-white border-indigo-600'
                                    : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                                }`}
                              >
                                Kelas {prefix}
                              </button>
                            );
                          })}
                          {specialFormClasses.length > 0 && (() => {
                            const allSpecialSelected = specialFormClasses.every((c) =>
                              selectedCls.includes(c)
                            );
                            return (
                              <button
                                type="button"
                                onClick={() => toggleClassGroupForSubject(subj, specialFormClasses)}
                                className={`px-2 py-0.5 rounded border font-semibold transition-colors ${
                                  allSpecialSelected
                                    ? 'bg-amber-600 text-white border-amber-600'
                                    : 'bg-amber-50 text-amber-800 border-amber-200 hover:bg-amber-100'
                                }`}
                              >
                                Kelas Khusus
                              </button>
                            );
                          })()}
                          <button
                            type="button"
                            onClick={() => setClassesForSubject(subj, formClassOptions)}
                            className="font-semibold text-indigo-600 hover:underline"
                          >
                            Pilih Semua
                          </button>
                          <button
                            type="button"
                            onClick={() => setClassesForSubject(subj, [])}
                            className="text-slate-500 hover:text-slate-700"
                          >
                            Kosongkan
                          </button>
                          {teachingSelectedSubjects.length > 1 && selectedCls.length > 0 && (
                            <button
                              type="button"
                              onClick={() => handleCopyClassesToAllSubjects(subj)}
                              className="inline-flex items-center gap-1 font-semibold text-emerald-700 hover:underline"
                              title="Salin kelas ini ke semua mata pelajaran lain yang dipilih"
                            >
                              <Copy className="w-3 h-3" />
                              Samakan ke Semua Mapel
                            </button>
                          )}
                        </div>
                      </div>

                      {formClassOptions.length > 0 ? (
                        <div className="grid grid-cols-2 min-[430px]:grid-cols-3 sm:grid-cols-6 lg:grid-cols-8 gap-1.5 max-h-40 overflow-y-auto pr-0.5">
                          {formClassOptions.map((cls) => {
                            const checked = selectedCls.includes(cls);
                            const special = isSpecialClass(cls, settings.specialClassMemberships);
                            return (
                              <label
                                key={`${subj}-${cls}`}
                                className={`flex items-center gap-1.5 px-2 py-2 sm:py-1.5 min-h-[40px] sm:min-h-0 rounded-lg border text-xs cursor-pointer transition-colors select-none ${
                                  checked
                                    ? 'bg-indigo-50 border-indigo-400 text-indigo-900 font-semibold'
                                    : 'bg-slate-50/70 border-slate-200 text-slate-700 hover:bg-slate-100'
                                }`}
                              >
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  onChange={() => toggleClassForSubject(subj, cls)}
                                  className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                                />
                                <span className="truncate">{cls}</span>
                                {special && (
                                  <span className="ml-auto text-[9px] px-1 rounded bg-amber-100 text-amber-800 font-semibold shrink-0">
                                    Khusus
                                  </span>
                                )}
                              </label>
                            );
                          })}
                        </div>
                      ) : (
                        <p className="text-[11px] text-slate-500">
                          Belum ada daftar kelas master. Tambahkan kelas di bawah atau melalui Data Siswa / Pengaturan.
                        </p>
                      )}

                      <div className="flex flex-col sm:flex-row sm:items-center gap-1.5 pt-1">
                        <input
                          type="text"
                          value={customClassInputs[subj] || ''}
                          onChange={(e) =>
                            setCustomClassInputs((prev) => ({ ...prev, [subj]: e.target.value }))
                          }
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              handleAddCustomClassForSubject(subj);
                            }
                          }}
                          placeholder={`+ Tambah kelas lain untuk ${subj} (contoh: X-A, X-B)...`}
                          className="w-full sm:flex-1 min-w-0 px-2.5 py-2 sm:py-1.5 text-xs border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                        />
                        <button
                          type="button"
                          onClick={() => handleAddCustomClassForSubject(subj)}
                          className="app-pressable min-h-[44px] sm:min-h-0 px-2.5 py-2 sm:py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 shrink-0 inline-flex items-center justify-center gap-1"
                        >
                          <Check className="w-3.5 h-3.5 text-indigo-600" />
                          Tambah Kelas
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
            <div>
              <label htmlFor="tch-email" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Email
              </label>
              <input
                id="tch-email"
                type="email"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="guru@sekolah.sch.id"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="tch-phone" className="block text-xs font-semibold text-slate-700 mb-1.5">
                No HP / WhatsApp
              </label>
              <input
                id="tch-phone"
                type="text"
                value={phone}
                onChange={(e) => setPhone(e.target.value)}
                placeholder="0812..."
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="tch-addr" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Alamat
              </label>
              <input
                id="tch-addr"
                type="text"
                value={address}
                onChange={(e) => setAddress(e.target.value)}
                placeholder="Alamat domisili"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>
          </div>

          <div>
            <label htmlFor="tch-photo-url" className="block text-xs font-semibold text-slate-700 mb-1.5">
              Foto Pendidik / Staf TU (Link Google Drive / Unggah File)
            </label>
            <div className="flex items-center gap-3">
              <PersonAvatar
                src={photo}
                fallbackSrc={getTeacherDummyPhoto(gender === 'P' ? 'P' : 'L', position)}
                alt={name || 'Preview foto guru/TU'}
                className="w-12 h-12 rounded-xl object-cover object-top border border-slate-200 bg-slate-100 shrink-0"
              />
              <div className="flex-1 flex flex-wrap items-center gap-2 min-w-0">
                <input
                  id="tch-photo-url"
                  type="text"
                  value={photo.startsWith('data:') ? '' : photo}
                  onChange={(e) => setPhoto(e.target.value)}
                  placeholder={
                    photo.startsWith('data:')
                      ? 'Foto file lokal terunggah (tempel link Drive untuk mengganti)'
                      : 'Tempel link Google Drive / URL foto...'
                  }
                  className="w-full sm:flex-1 sm:min-w-[200px] px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
                <label className="app-pressable min-h-[44px] sm:min-h-0 cursor-pointer px-3 py-2 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5 whitespace-nowrap">
                  <ImagePlus className="w-4 h-4 text-indigo-600" />
                  <span>{photo ? 'Ganti File' : 'Unggah Foto'}</span>
                  <input type="file" accept="image/*" className="hidden" onChange={handlePhotoUpload} />
                </label>
                {photo && (
                  <button
                    type="button"
                    onClick={() => {
                      setPhoto('');
                      onToast('info', 'Foto guru dihapus dari pratinjau.');
                    }}
                    className="app-pressable min-h-[44px] sm:min-h-0 px-2.5 py-2 rounded-lg border border-rose-200 text-xs text-rose-600 hover:bg-rose-50 whitespace-nowrap"
                  >
                    Hapus
                  </button>
                )}
              </div>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              {photo
                ? 'Menampilkan foto dari Google Drive / unggahan (otomatis memakai foto dummy jika gagal dimuat).'
                : 'Belum ada foto — otomatis menampilkan foto dummy Guru atau Staf TU sesuai jabatan dan jenis kelamin.'}
            </p>
          </div>

          {/* Akun Login Portal (Username & Password) */}
          <div className="rounded-xl border border-indigo-200/90 bg-indigo-50/40 p-3.5 sm:p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label className="inline-flex items-center gap-2 cursor-pointer select-none">
                {linkedAccount ? (
                  <KeyRound className="w-4 h-4 text-indigo-600 shrink-0" />
                ) : (
                  <input
                    type="checkbox"
                    checked={createAccount}
                    onChange={(e) => setCreateAccount(e.target.checked)}
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                )}
                <span className="text-xs font-bold text-slate-900">
                  {linkedAccount
                    ? 'Akun Login Portal Terhubung (Username & Password)'
                    : editingId
                    ? 'Buat Akun Login Portal untuk Guru Ini'
                    : 'Sekaligus Buat Akun Login Portal (Username & Password)'}
                </span>
              </label>

              {linkedAccount && (
                <span
                  className={`text-[11px] font-semibold ${
                    linkedAccount.hasPassword ? 'text-emerald-700' : 'text-amber-700'
                  }`}
                >
                  {linkedAccount.hasPassword
                    ? 'Password Sudah Terpasang'
                    : 'Belum Ada Password'}
                </span>
              )}
            </div>

            {(createAccount || Boolean(linkedAccount)) && (
              <div className="space-y-3 pt-1">
                <p className="text-[11px] text-slate-600">
                  Isi <strong>Username &amp; Password</strong> agar guru langsung dapat masuk ke portal. Jika kolom Email di atas juga diisi, guru dapat login memakai Google maupun Username &amp; Password.
                </p>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
                  <div>
                    <div className="flex items-center justify-between gap-2 mb-1.5">
                      <label htmlFor="tch-acc-username" className="block text-xs font-semibold text-slate-700">
                        Username Login {!email.trim() && <span className="text-rose-600">*</span>}
                      </label>
                      <button
                        type="button"
                        onClick={() => {
                          const suggested = suggestUsernameFromTeacher(name, email);
                          if (!suggested) {
                            onToast('info', 'Isi Nama Lengkap atau Email terlebih dahulu untuk saran username.');
                            return;
                          }
                          setAccountUsername(suggested);
                        }}
                        className="text-[11px] font-semibold text-indigo-600 hover:text-indigo-800 hover:underline whitespace-nowrap"
                      >
                        Isi Otomatis
                      </button>
                    </div>
                    <div className="relative">
                      <User className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                      <input
                        id="tch-acc-username"
                        type="text"
                        autoComplete="off"
                        value={accountUsername}
                        onChange={(e) => setAccountUsername(e.target.value)}
                        placeholder="contoh: budi.santoso"
                        className="w-full pl-8 pr-3 py-2 text-sm font-mono-tabular bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                      />
                    </div>
                    <p className="mt-1 text-[11px] text-slate-500">
                      3–40 karakter huruf kecil, angka, (.), (_), atau (-).
                    </p>
                  </div>

                  <div>
                    <label htmlFor="tch-acc-password" className="block text-xs font-semibold text-slate-700 mb-1.5">
                      {linkedAccount?.hasPassword ? 'Password Baru (Opsional)' : 'Password Login'}{' '}
                      {!linkedAccount?.hasPassword && accountUsername.trim() && (
                        <span className="text-rose-600">*</span>
                      )}
                    </label>
                    <div className="relative">
                      <Lock className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                      <input
                        id="tch-acc-password"
                        type={showAccountPassword ? 'text' : 'password'}
                        autoComplete="new-password"
                        value={accountPassword}
                        onChange={(e) => setAccountPassword(e.target.value)}
                        placeholder={
                          linkedAccount?.hasPassword
                            ? 'Kosongkan jika tetap'
                            : 'Minimal 6 karakter'
                        }
                        className="w-full pl-8 pr-9 py-2 text-sm bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                      />
                      <button
                        type="button"
                        onClick={() => setShowAccountPassword((prev) => !prev)}
                        aria-label={showAccountPassword ? 'Sembunyikan password' : 'Tampilkan password'}
                        className="absolute right-1 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 p-2 rounded-md"
                      >
                        {showAccountPassword ? (
                          <EyeOff className="w-4 h-4" />
                        ) : (
                          <Eye className="w-4 h-4" />
                        )}
                      </button>
                    </div>
                    <p className="mt-1 text-[11px] text-slate-500">
                      Di-hash aman di server (minimal 6 karakter).
                    </p>
                  </div>

                  <div>
                    <label htmlFor="tch-acc-role" className="block text-xs font-semibold text-slate-700 mb-1.5">
                      Peran / Hak Akses Akun
                    </label>
                    <select
                      id="tch-acc-role"
                      value={isProtectedBootstrapAccount ? 'Admin' : accountRole}
                      disabled={isProtectedBootstrapAccount}
                      onChange={(e) => {
                        setAccountRole(e.target.value as AccountRole);
                        setAccountRoleTouched(true);
                      }}
                      className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
                    >
                      {ACCOUNT_ROLE_OPTIONS.map((r) => (
                        <option key={r} value={r}>
                          {r}
                        </option>
                      ))}
                    </select>
                    <p className="mt-1 text-[11px] text-slate-500">
                      {isProtectedBootstrapAccount
                        ? 'Akun Admin utama terkunci sebagai Admin.'
                        : 'Otomatis menyesuaikan jabatan guru.'}
                    </p>
                  </div>
                </div>
              </div>
            )}
          </div>

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              disabled={submitting}
              onClick={() => {
                clearTeacherFormDraft(draftStorageKey);
                resetForm();
                setFormModalOpen(false);
              }}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center disabled:opacity-60"
            >
              Batal
            </button>
            <button
              type="button"
              disabled={submitting}
              onClick={() => resetForm(!editingId)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center disabled:opacity-60"
            >
              Reset
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto disabled:opacity-60"
            >
              <UserCheck className="w-4 h-4" />
              {submitting
                ? 'Menyimpan...'
                : editingId
                ? 'Simpan Perubahan'
                : createAccount
                ? 'Simpan Guru & Buat Akun'
                : 'Tambahkan Guru'}
            </button>
          </div>
        </form>
      </FormModal>

      <FormModal
        open={importModalOpen}
        title="Impor Massal Data Guru (Excel / CSV / Tempel)"
        subtitle="Urutan kolom: NIP, Nama Lengkap, L/P, Jabatan, Mata Pelajaran, Kepegawaian, Status, Email, No HP, Alamat, Link Foto (opsional)"
        maxWidthClass="max-w-2xl"
        onClose={() => setImportModalOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={handleDownloadTemplate}
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-slate-200 hover:bg-slate-50 text-xs font-semibold text-slate-700"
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
                id="teacher-file-upload"
              />
              <label
                htmlFor="teacher-file-upload"
                className="app-pressable min-h-[44px] sm:min-h-0 cursor-pointer px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5"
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
            placeholder="Tempel baris data guru dari Excel (Tab / CSV)..."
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
