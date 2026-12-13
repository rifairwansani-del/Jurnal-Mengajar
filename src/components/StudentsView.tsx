import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ImagePlus,
  Layers,
  Pencil,
  Plus,
  Search,
  Trash2,
  Upload,
  UserPlus,
  Users,
} from 'lucide-react';
import { PortalDatabase, Student, StudentStatus, SystemSettings, Teacher } from '../types';
import {
  exportDatasetToPdf,
  exportDatasetToWordDoc,
  exportRowsToXls,
  exportRowsToXlsx,
  printDatasetExact,
} from '../utils/exportHelpers';
import {
  compareClassNames,
  compareStudentsByClassAndAbsent,
  compressImageFileToDataUrl,
  formatLongDateId,
  getClassesForStudent,
  getSpecialClassMemberIds,
  getStudentDummyPhoto,
  getStudentsForClass,
  getTodayISO,
  isSpecialClass,
  normalizeDateToISO,
  normalizePhotoInputUrl,
} from '../utils/portalHelpers';
import { ConfirmDialogState } from './FeedbackUI';
import { FormModal } from './FormModal';
import { PersonAvatar } from './PersonAvatar';
import { SpecialClassModal } from './SpecialClassModal';
import { StudentDetailModal } from './StudentDetailModal';
import { TableExportToolbar } from './TableExportToolbar';
import { resolveUserRoleScope } from '../utils/rolePermissions';
import {
  buildFormDraftKey,
  clearFormDraft,
  readFormDraft,
  writeFormDraft,
} from '../utils/formDraftStorage';

interface StudentFormDraft {
  open: boolean;
  editingId: string | null;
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
  gender: 'L' | 'P' | '';
  status: StudentStatus | '';
  homeroomTeacher: string;
  counselorTeacher: string;
  entryYear: string;
}

interface StudentsViewProps {
  db: PortalDatabase;
  onUpsertStudent: (student: Student) => void;
  onImportStudentsBatch: (incoming: Omit<Student, 'id'>[]) => { added: number; updated: number };
  onDeleteStudent: (id: string) => void;
  onDeleteStudentsBatch: (ids: string[]) => void;
  onUpdateSettings?: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onBatchUpdateTeachers?: (teachers: Teacher[]) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

const STUDENT_STATUS_OPTIONS: StudentStatus[] = ['Aktif', 'Pindah', 'Lulus', 'Nonaktif'];

const EXCEL_HEADERS_16 = [
  'NIS',
  'NISN',
  'Nama',
  'Kelas',
  'No Absen',
  'Tempat',
  'Tanggal Lahir',
  'Email',
  'Foto',
  'ALAMAT',
  'NO_HP',
  'JENIS_KELAMIN',
  'Status',
  'Wali Kelas',
  'Guru BK',
  'Tahun Masuk',
];

export function StudentsView({
  db,
  onUpsertStudent,
  onImportStudentsBatch,
  onDeleteStudent,
  onDeleteStudentsBatch,
  onUpdateSettings,
  onBatchUpdateTeachers,
  onToast,
  onConfirm,
}: StudentsViewProps) {
  const { students, teachers, settings } = db;
  const roleScope = useMemo(() => resolveUserRoleScope(db), [db]);
  const { caps } = roleScope;

  const scopedStudents = useMemo(() => {
    if (caps.isAdmin || caps.isPrincipal) return students;
    return students.filter((st) => roleScope.canEditStudentRecord(st));
  }, [students, caps.isAdmin, caps.isPrincipal, roleScope]);

  const classOptions = useMemo(() => {
    const set = new Set(settings.masterClasses);
    Object.keys(settings.specialClassMemberships || {}).forEach((cls) => {
      if (cls) set.add(cls);
    });
    students.forEach((s) => {
      if (s.className) set.add(s.className);
    });
    const base = Array.from(set).sort(compareClassNames);
    if (roleScope.allowedClasses === null) return base;
    const allowedSet = new Set(roleScope.allowedClasses);
    return base.filter((c) => allowedSet.has(c));
  }, [settings.masterClasses, settings.specialClassMemberships, students, roleScope.allowedClasses]);

  const waliOptions = useMemo(() => {
    const set = new Set<string>();
    teachers
      .filter((t) => (t.position || '').toLowerCase().includes('wali'))
      .forEach((t) => {
        if (t.name) set.add(t.name);
      });
    if (settings.teacherName) set.add(settings.teacherName);
    teachers.forEach((t) => {
      if (t.name) set.add(t.name);
    });
    return Array.from(set);
  }, [teachers, settings.teacherName]);

  const bkOptions = useMemo(() => {
    const set = new Set<string>();
    teachers
      .filter(
        (t) =>
          (t.position || '').toLowerCase().includes('bk') ||
          (t.subject || '').toLowerCase().includes('bimbingan konseling')
      )
      .forEach((t) => {
        if (t.name) set.add(t.name);
      });
    teachers.forEach((t) => {
      if (t.name) set.add(t.name);
    });
    if (settings.teacherName) set.add(settings.teacherName);
    return Array.from(set);
  }, [teachers, settings.teacherName]);

  // Add/Edit Student Form (16 fields)
  const [editingId, setEditingId] = useState<string | null>(null);
  const [nis, setNis] = useState('');
  const [nisn, setNisn] = useState('');
  const [name, setName] = useState('');
  const [className, setClassName] = useState('');
  const [absentNo, setAbsentNo] = useState('');
  const [birthPlace, setBirthPlace] = useState('');
  const [birthDate, setBirthDate] = useState('');
  const [email, setEmail] = useState('');
  const [photo, setPhoto] = useState('');
  const [address, setAddress] = useState('');
  const [phone, setPhone] = useState('');
  const [gender, setGender] = useState<'L' | 'P' | ''>('');
  const [status, setStatus] = useState<StudentStatus | ''>('');
  const [homeroomTeacher, setHomeroomTeacher] = useState('');
  const [counselorTeacher, setCounselorTeacher] = useState('');
  const [entryYear, setEntryYear] = useState('2025');

  // Import Box
  const [pasteText, setPasteText] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Table Filters & Multi-Select
  const [searchQuery, setSearchQuery] = useState('');
  const [classFilter, setClassFilter] = useState('');
  const [statusFilter, setStatusFilter] = useState('');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [formModalOpen, setFormModalOpen] = useState(false);
  const [importModalOpen, setImportModalOpen] = useState(false);
  const [specialModalOpen, setSpecialModalOpen] = useState(false);
  const [detailStudent, setDetailStudent] = useState<Student | null>(null);

  const draftStorageKey = useMemo(
    () =>
      buildFormDraftKey(
        'student',
        db.session.email || db.session.accountId || db.session.userName,
        db.session.academicYear,
        db.session.semester
      ),
    [db.session.email, db.session.accountId, db.session.userName, db.session.academicYear, db.session.semester]
  );

  useEffect(() => {
    if (!caps.canEditStudents) return;
    const saved = readFormDraft<StudentFormDraft>(draftStorageKey);
    if (!saved || !saved.open) return;
    const savedEditingId = typeof saved.editingId === 'string' ? saved.editingId : null;
    if (!caps.isAdmin && !savedEditingId) return;
    setEditingId(savedEditingId);
    if (typeof saved.nis === 'string') setNis(saved.nis);
    if (typeof saved.nisn === 'string') setNisn(saved.nisn);
    if (typeof saved.name === 'string') setName(saved.name);
    if (typeof saved.className === 'string') setClassName(saved.className);
    if (typeof saved.absentNo === 'string') setAbsentNo(saved.absentNo);
    if (typeof saved.birthPlace === 'string') setBirthPlace(saved.birthPlace);
    if (typeof saved.birthDate === 'string') setBirthDate(saved.birthDate);
    if (typeof saved.email === 'string') setEmail(saved.email);
    if (typeof saved.photo === 'string') setPhoto(saved.photo);
    if (typeof saved.address === 'string') setAddress(saved.address);
    if (typeof saved.phone === 'string') setPhone(saved.phone);
    if (saved.gender === 'L' || saved.gender === 'P' || saved.gender === '') setGender(saved.gender);
    if (
      saved.status === 'Aktif' ||
      saved.status === 'Pindah' ||
      saved.status === 'Lulus' ||
      saved.status === 'Nonaktif' ||
      saved.status === ''
    ) {
      setStatus(saved.status);
    }
    if (typeof saved.homeroomTeacher === 'string') setHomeroomTeacher(saved.homeroomTeacher);
    if (typeof saved.counselorTeacher === 'string') setCounselorTeacher(saved.counselorTeacher);
    if (typeof saved.entryYear === 'string') setEntryYear(saved.entryYear);
    setFormModalOpen(true);
  }, [draftStorageKey, caps.canEditStudents, caps.isAdmin]);

  useEffect(() => {
    if (!formModalOpen) return;
    writeFormDraft<StudentFormDraft>(
      draftStorageKey,
      {
        open: true,
        editingId,
        nis,
        nisn,
        name,
        className,
        absentNo,
        birthPlace,
        birthDate,
        email,
        photo,
        address,
        phone,
        gender,
        status,
        homeroomTeacher,
        counselorTeacher,
        entryYear,
      },
      (d) => ({ ...d, photo: d.photo.startsWith('data:') ? '' : d.photo })
    );
  }, [
    formModalOpen,
    draftStorageKey,
    editingId,
    nis,
    nisn,
    name,
    className,
    absentNo,
    birthPlace,
    birthDate,
    email,
    photo,
    address,
    phone,
    gender,
    status,
    homeroomTeacher,
    counselorTeacher,
    entryYear,
  ]);

  const resetForm = () => {
    setEditingId(null);
    setNis('');
    setNisn('');
    setName('');
    setClassName('');
    setAbsentNo('');
    setBirthPlace('');
    setBirthDate('');
    setEmail('');
    setPhoto('');
    setAddress('');
    setPhone('');
    setGender('');
    setStatus('');
    setHomeroomTeacher('');
    setCounselorTeacher('');
    setEntryYear('2025');
  };

  const handlePhotoUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      onToast('error', 'Ukuran file foto siswa maksimal 2 MB.');
      return;
    }
    const compressed = await compressImageFileToDataUrl(file, 420, 200000);
    setPhoto(compressed);
    onToast('success', 'Foto siswa berhasil diunggah ke pratinjau. Klik Simpan untuk menyimpan.');
  };

  const handleSubmitStudent = (e: React.FormEvent) => {
    e.preventDefault();
    if (!caps.canEditStudents) {
      onToast('error', 'Peran Anda tidak memiliki izin mengubah data siswa.');
      return;
    }
    if (!caps.isAdmin && !editingId) {
      onToast('error', 'Hanya Admin yang dapat menambahkan siswa baru.');
      return;
    }
    const existing = editingId ? students.find((s) => s.id === editingId) : undefined;
    if (!caps.isAdmin) {
      if (!existing || !roleScope.canEditStudentRecord(existing)) {
        onToast('error', 'Anda tidak memiliki izin mengedit siswa di luar lingkup binaan Anda.');
        return;
      }
    }
    if (!nis.trim() || !name.trim() || !className.trim() || !gender || !status) {
      onToast('error', 'NIS, Nama Lengkap, Kelas, Jenis Kelamin, dan Status wajib diisi.');
      return;
    }

    onUpsertStudent({
      ...(existing?.academicYear ? { academicYear: existing.academicYear } : {}),
      ...(existing?.semester ? { semester: existing.semester } : {}),
      id: editingId ?? `st-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      nis: !caps.isAdmin && existing ? existing.nis : nis.trim(),
      nisn: !caps.isAdmin && existing ? existing.nisn || '' : nisn.trim(),
      name: name.trim(),
      className: !caps.isAdmin && existing ? existing.className : className.trim(),
      absentNo: absentNo.trim(),
      birthPlace: birthPlace.trim(),
      birthDate: birthDate.trim() ? normalizeDateToISO(birthDate.trim(), birthDate.trim()) : '',
      email: email.trim(),
      photo: normalizePhotoInputUrl(photo),
      address: address.trim(),
      phone: phone.trim(),
      gender,
      status,
      homeroomTeacher:
        !caps.isAdmin && existing ? existing.homeroomTeacher || '' : homeroomTeacher.trim(),
      counselorTeacher:
        !caps.isAdmin && existing ? existing.counselorTeacher || '' : counselorTeacher.trim(),
      entryYear: entryYear.trim(),
    });
    onToast('success', editingId ? 'Data siswa berhasil diperbarui.' : 'Siswa baru berhasil ditambahkan.');
    clearFormDraft(draftStorageKey);
    resetForm();
    setFormModalOpen(false);
  };

  const handleEditClick = (st: Student) => {
    if (!caps.canEditStudents || !roleScope.canEditStudentRecord(st)) {
      onToast('error', 'Anda tidak memiliki izin untuk mengedit data siswa ini.');
      return;
    }
    setEditingId(st.id);
    setNis(st.nis);
    setNisn(st.nisn || '');
    setName(st.name);
    setClassName(st.className);
    setAbsentNo(st.absentNo || '');
    setBirthPlace(st.birthPlace || '');
    setBirthDate(st.birthDate || '');
    setEmail(st.email || '');
    setPhoto(st.photo || '');
    setAddress(st.address || '');
    setPhone(st.phone || '');
    setGender(st.gender);
    setStatus(st.status || 'Aktif');
    setHomeroomTeacher(st.homeroomTeacher || '');
    setCounselorTeacher(st.counselorTeacher || '');
    setEntryYear(st.entryYear || '');
    setFormModalOpen(true);
  };

  const handleDeleteClick = (st: Student) => {
    if (!caps.canDeleteStudents) {
      onToast('error', 'Hanya Admin yang dapat menghapus data siswa.');
      return;
    }
    onConfirm({
      title: 'Hapus Data Siswa',
      description: `Hapus siswa "${st.name}" (NIS ${st.nis}) dari kelas ${st.className}? Nilai terkait siswa ini juga akan dihapus.`,
      confirmLabel: 'Hapus Siswa',
      danger: true,
      onConfirm: () => {
        onDeleteStudent(st.id);
        onToast('success', `Siswa ${st.name} dihapus.`);
      },
    });
  };

  // Download Excel Template (16 columns)
  const handleDownloadTemplate = () => {
    const rows = [
      EXCEL_HEADERS_16,
      [
        '25101',
        '0091234599',
        'Ahmad Fauzan',
        classOptions[0] || 'X-A',
        '01',
        'Kudus',
        '2009-05-14',
        'ahmad.25101@siswa.sch.id',
        '',
        'Jl. Pramuka No. 10, Kudus',
        '085712349901',
        'L',
        'Aktif',
        waliOptions[0] || 'Dra. Siti Aminah, M.Pd.',
        bkOptions[0] || 'Ratna Kusumawati, S.Psi.',
        '2025',
      ],
      [
        '25102',
        '0091234598',
        'Siti Nurhaliza',
        classOptions[0] || 'X-A',
        '02',
        'Jepara',
        '2009-08-21',
        'siti.25102@siswa.sch.id',
        '',
        'Desa Rendeng RT 02/01, Kudus',
        '085712349902',
        'P',
        'Aktif',
        waliOptions[0] || 'Dra. Siti Aminah, M.Pd.',
        bkOptions[0] || 'Ratna Kusumawati, S.Psi.',
        '2025',
      ],
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [
      { wch: 10 },
      { wch: 14 },
      { wch: 26 },
      { wch: 12 },
      { wch: 10 },
      { wch: 14 },
      { wch: 14 },
      { wch: 24 },
      { wch: 14 },
      { wch: 28 },
      { wch: 15 },
      { wch: 14 },
      { wch: 10 },
      { wch: 24 },
      { wch: 24 },
      { wch: 12 },
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Template Siswa');
    XLSX.writeFile(wb, 'Template_Impor_Siswa_Lengkap_E-Guru.xlsx');
    onToast('success', 'Template Excel (.xlsx) 16 kolom berhasil diunduh.');
  };

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const classStudentIds =
      classFilter && classFilter !== 'ALL'
        ? new Set(
            getStudentsForClass(
              scopedStudents,
              classFilter,
              settings.specialClassMemberships
            ).map((s) => s.id)
          )
        : null;
    return scopedStudents
      .filter((s) => {
        if (classStudentIds && !classStudentIds.has(s.id)) return false;
        if (statusFilter && statusFilter !== 'ALL' && (s.status || 'Aktif') !== statusFilter) return false;
        if (q) {
          const specialLabels = getClassesForStudent(s, settings.specialClassMemberships)
            .join(' ')
            .toLowerCase();
          return (
            s.name.toLowerCase().includes(q) ||
            s.nis.toLowerCase().includes(q) ||
            (s.nisn || '').toLowerCase().includes(q) ||
            s.className.toLowerCase().includes(q) ||
            specialLabels.includes(q) ||
            (s.email || '').toLowerCase().includes(q) ||
            (s.homeroomTeacher || '').toLowerCase().includes(q)
          );
        }
        return true;
      })
      .sort(compareStudentsByClassAndAbsent);
  }, [scopedStudents, classFilter, statusFilter, searchQuery, settings.specialClassMemberships]);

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
      filteredStudents.length > 0 &&
      filteredStudents.every((s) => selectedIds.has(s.id))
    ) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(filteredStudents.map((s) => s.id)));
    }
  };

  const handleBulkDelete = () => {
    if (!caps.canDeleteStudents) {
      onToast('error', 'Hanya Admin yang dapat menghapus data siswa.');
      return;
    }
    if (selectedIds.size === 0) return;
    const count = selectedIds.size;
    onConfirm({
      title: 'Hapus Siswa Terpilih',
      description: `Hapus ${count} data siswa yang dipilih beserta data nilai terkait?`,
      confirmLabel: `Hapus ${count} Siswa`,
      danger: true,
      onConfirm: () => {
        onDeleteStudentsBatch(Array.from(selectedIds));
        setSelectedIds(new Set());
        onToast('success', `${count} siswa berhasil dihapus.`);
      },
    });
  };

  const exportSourceStudents = useMemo(() => {
    if (selectedIds.size > 0) {
      const chosen = filteredStudents.filter((s) => selectedIds.has(s.id));
      if (chosen.length > 0) return chosen;
    }
    return filteredStudents;
  }, [filteredStudents, selectedIds]);

  const buildStudentRows16 = () =>
    exportSourceStudents.map((s) => [
      s.nis,
      s.nisn || '',
      s.name,
      s.className,
      s.absentNo || '',
      s.birthPlace || '',
      s.birthDate || '',
      s.email || '',
      s.photo && s.photo.startsWith('http') ? s.photo : '',
      s.address || '',
      s.phone || '',
      s.gender,
      s.status || 'Aktif',
      s.homeroomTeacher || '',
      s.counselorTeacher || '',
      s.entryYear || '',
    ]);

  const buildStudentPrintMatrix = () => ({
    headers: ['No', 'NIS', 'NISN', 'Nama Siswa', 'Kelas', 'No Absen', 'L/P', 'Status', 'No HP', 'Wali Kelas', 'Guru BK', 'Thn Masuk'],
    rows: exportSourceStudents.map((s, idx) => [
      idx + 1,
      s.nis,
      s.nisn || '-',
      s.name,
      s.className,
      s.absentNo || '-',
      s.gender,
      s.status || 'Aktif',
      s.phone || '-',
      s.homeroomTeacher || '-',
      s.counselorTeacher || '-',
      s.entryYear || '-',
    ]),
  });

  // Export Students to Excel (16 columns)
  const handleExportXlsx = () => {
    if (exportSourceStudents.length === 0) {
      onToast('error', 'Tidak ada data siswa untuk diekspor.');
      return;
    }
    exportRowsToXlsx(
      'Data Siswa',
      EXCEL_HEADERS_16,
      buildStudentRows16(),
      `Data_Siswa_Lengkap_E-Guru_${getTodayISO()}.xlsx`
    );
    onToast('success', `${exportSourceStudents.length} data siswa berhasil diekspor ke XLSX.`);
  };

  const handleExportXls = () => {
    if (exportSourceStudents.length === 0) {
      onToast('error', 'Tidak ada data siswa untuk diekspor.');
      return;
    }
    exportRowsToXls(
      'Data Siswa',
      EXCEL_HEADERS_16,
      buildStudentRows16(),
      `Data_Siswa_Lengkap_E-Guru_${getTodayISO()}.xls`
    );
    onToast('success', `${exportSourceStudents.length} data siswa berhasil diekspor ke XLS.`);
  };

  // Parse pasted text or Excel rows (supports both 16-column and compact 4-column formats)
  const parseRawRowsToStudents = (rawRows: string[][]): Omit<Student, 'id'>[] => {
    const result: Omit<Student, 'id'>[] = [];
    rawRows.forEach((cols, index) => {
      if (cols.length < 2) return;
      const clean = (idx: number) => String(cols[idx] ?? '').trim();

      if (
        index === 0 &&
        (clean(0).toLowerCase() === 'nis' ||
          clean(1).toLowerCase() === 'nisn' ||
          clean(2).toLowerCase() === 'nama')
      ) {
        return;
      }

      // Compact 4-column fallback: NIS | Nama | L/P | Kelas (+ optional photo URL in col 5)
      if (cols.length <= 5) {
        const c0 = clean(0);
        const c1 = clean(1);
        const c2 = clean(2).toUpperCase();
        const c3 = clean(3);
        const c4 = clean(4);
        if (!c1 && !c0) return;
        result.push({
          nis: c0,
          nisn: '',
          name: c1 || c0,
          className: c3 || classOptions[0] || 'X-A',
          absentNo: '',
          birthPlace: '',
          birthDate: '',
          email: '',
          photo: /^https?:\/\//i.test(c4) ? normalizePhotoInputUrl(c4) : '',
          address: '',
          phone: '',
          gender: c2.startsWith('P') ? 'P' : 'L',
          status: 'Aktif',
          homeroomTeacher: '',
          counselorTeacher: '',
          entryYear: '2025',
        });
        return;
      }

      // Full 16-column format
      const sNis = clean(0);
      const sNisn = clean(1);
      const sName = clean(2);
      const sClass = clean(3) || classOptions[0] || 'X-A';
      if (!sName && !sNis) return;

      const rawGender = clean(11).toUpperCase();
      const rawStatus = clean(12);
      const validStatus: StudentStatus = STUDENT_STATUS_OPTIONS.includes(rawStatus as StudentStatus)
        ? (rawStatus as StudentStatus)
        : 'Aktif';

      result.push({
        nis: sNis,
        nisn: sNisn,
        name: sName || sNis,
        className: sClass,
        absentNo: clean(4),
        birthPlace: clean(5),
        birthDate: clean(6) ? normalizeDateToISO(clean(6), clean(6)) : '',
        email: clean(7),
        photo: normalizePhotoInputUrl(clean(8)),
        address: clean(9),
        phone: clean(10),
        gender: rawGender.startsWith('P') ? 'P' : 'L',
        status: validStatus,
        homeroomTeacher: clean(13),
        counselorTeacher: clean(14),
        entryYear: clean(15),
      });
    });
    return result;
  };

  const handleImportPaste = () => {
    if (!caps.isAdmin) {
      onToast('error', 'Hanya Admin yang dapat mengimpor data siswa.');
      return;
    }
    const lines = pasteText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (lines.length === 0) {
      onToast('error', 'Tempelkan baris data siswa dari Excel/CSV terlebih dahulu.');
      return;
    }

    const matrix = lines.map((line) => {
      if (line.includes('\t')) return line.split('\t');
      if (line.includes(';')) return line.split(';');
      return line.split(',');
    });

    const parsed = parseRawRowsToStudents(matrix);
    if (parsed.length === 0) {
      onToast('error', 'Format data tidak dikenali. Gunakan template 16 kolom atau format 4 kolom.');
      return;
    }

    onConfirm({
      title: 'Simpan Data Impor Siswa?',
      description: `Ditemukan ${parsed.length} data siswa siap disimpan ke database. Apakah Anda ingin menyimpan data impor ini sekarang?`,
      confirmLabel: 'Ya, Simpan Data',
      onConfirm: () => {
        const stats = onImportStudentsBatch(parsed);
        setPasteText('');
        setImportModalOpen(false);
        onToast(
          'success',
          `Impor selesai: ${stats.added} siswa baru ditambahkan, ${stats.updated} data diperbarui.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor data siswa dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!caps.isAdmin) {
      onToast('error', 'Hanya Admin yang dapat mengimpor data siswa.');
      return;
    }
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const firstSheet = wb.SheetNames[0];
      if (!firstSheet) {
        onToast('error', 'File Excel/CSV tidak memiliki lembar kerja.');
        return;
      }
      const ws = wb.Sheets[firstSheet];
      const rows = XLSX.utils.sheet_to_json<string[]>(ws, { header: 1, defval: '' }).map(
        (row, rIdx) => {
          const nextRow = [...row];
          const photoCellAddr = XLSX.utils.encode_cell({ r: rIdx, c: 8 });
          const photoCell = ws[photoCellAddr] as XLSX.CellObject | undefined;
          const rawVal = String(nextRow[8] ?? '').trim();
          if (photoCell?.l?.Target && !/^https?:\/\//i.test(rawVal)) {
            nextRow[8] = photoCell.l.Target;
          }
          return nextRow;
        }
      );
      const parsed = parseRawRowsToStudents(rows);
      if (parsed.length === 0) {
        onToast('error', 'Tidak ditemukan baris siswa yang valid di dalam file.');
        return;
      }
      onConfirm({
        title: 'Simpan Data Impor Siswa?',
        description: `File "${file.name}" berisi ${parsed.length} data siswa valid. Apakah Anda ingin menyimpan data impor ini ke database?`,
        confirmLabel: 'Ya, Simpan Data',
        onConfirm: () => {
          const stats = onImportStudentsBatch(parsed);
          setImportModalOpen(false);
          onToast(
            'success',
            `Impor file "${file.name}" selesai: ${stats.added} ditambahkan, ${stats.updated} diperbarui.`
          );
        },
        onCancel: () => {
          onToast('info', `Impor file "${file.name}" dibatalkan, data belum disimpan.`);
        },
      });
    } catch {
      onToast('error', 'Gagal membaca file. Pastikan format .xlsx, .xls, atau .csv valid.');
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  return (
    <div className="space-y-6">
      {(roleScope.emptyScopeNotice || !caps.isAdmin) && (
        <div
          className={`px-4 py-3 rounded-xl border text-xs sm:text-sm ${
            roleScope.emptyScopeNotice
              ? 'bg-amber-50 border-amber-200 text-amber-800'
              : 'bg-slate-50 border-slate-200 text-slate-700'
          }`}
        >
          {roleScope.emptyScopeNotice ? (
            <p className="font-medium">{roleScope.emptyScopeNotice}</p>
          ) : caps.isPrincipal ? (
            <p>
              <strong>Mode Supervisi Kepala Sekolah (Baca-Saja):</strong> Anda dapat melihat, memfilter, dan mencetak seluruh data induk siswa. Penambahan/penghapusan siswa hanya dapat dilakukan oleh Admin.
            </p>
          ) : (
            <p>
              <strong>Lingkup Binaan ({caps.role}):</strong> Menampilkan siswa pada cakupan Anda ({roleScope.scopeSummary}). Anda dapat memperbarui biodata siswa binaan, namun perubahan kelas/wali/penghapusan dikelola Admin.
            </p>
          )}
        </div>
      )}

      {/* Horizontal Sub-Menu & Action Bar */}
      <nav
        aria-label="Sub-menu Manajemen Data Siswa"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex flex-col sm:flex-row sm:flex-wrap sm:items-center sm:justify-between gap-2"
      >
        <div className="flex items-center gap-1.5 overflow-x-auto no-scrollbar pb-0.5 sm:pb-0">
          <span className="px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 text-white shadow-xs text-xs sm:text-sm font-semibold inline-flex items-center gap-2 whitespace-nowrap shrink-0">
            <Users className="w-4 h-4 shrink-0" />
            <span>Daftar Siswa Terdaftar</span>
            <span className="px-1.5 py-0.5 rounded bg-white/20 text-white text-[11px] font-bold tabular-nums">
              {scopedStudents.length}
            </span>
          </span>
          {caps.isAdmin && caps.canManageSpecialClasses && onUpdateSettings && (
            <button
              type="button"
              onClick={() => setSpecialModalOpen(true)}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <Layers className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>Kelas Khusus (TKA)</span>
              {Object.keys(settings.specialClassMemberships || {}).length > 0 && (
                <span className="px-1.5 py-0.5 rounded bg-indigo-50 text-indigo-700 text-[11px] font-bold tabular-nums">
                  {Object.keys(settings.specialClassMemberships || {}).length}
                </span>
              )}
            </button>
          )}
          {caps.isAdmin && (
            <button
              type="button"
              onClick={() => setImportModalOpen(true)}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-slate-700 hover:bg-slate-100 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4 text-indigo-600 shrink-0" />
              <span>Impor Massal &amp; Template</span>
            </button>
          )}
        </div>
        {caps.isAdmin && (
          <button
            type="button"
            onClick={() => {
              resetForm();
              setFormModalOpen(true);
            }}
            className="app-pressable w-full sm:w-auto px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 shadow-xs"
          >
            <UserPlus className="w-4 h-4 shrink-0" />
            <span>Tambah Siswa Baru</span>
          </button>
        )}
      </nav>

      {/* Tabel Data Siswa Lengkap (max-h-[420px], sticky header) */}
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
          <div className="flex flex-col lg:flex-row lg:items-end lg:justify-between gap-3">
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Daftar Siswa Terdaftar ({filteredStudents.length})
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Pilih siswa untuk hapus massal, ekspor Excel/Word/PDF, atau cetak resmi
              </p>
            </div>

            <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
              <div className="w-full sm:w-auto">
                <label htmlFor="stu-filter-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Kelas
                </label>
                <select
                  id="stu-filter-class"
                  value={classFilter}
                  onChange={(e) => setClassFilter(e.target.value)}
                  aria-label="Filter data siswa menurut kelas"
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

              <div className="w-full sm:w-auto">
                <label htmlFor="stu-filter-status" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Status Siswa
                </label>
                <select
                  id="stu-filter-status"
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value)}
                  aria-label="Filter status siswa"
                  className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="">--Pilih Status--</option>
                  <option value="ALL">Semua Status</option>
                  {STUDENT_STATUS_OPTIONS.map((stOpt) => (
                    <option key={stOpt} value={stOpt}>
                      {stOpt}
                    </option>
                  ))}
                </select>
              </div>

              <div className="min-[430px]:col-span-2 sm:col-span-1 w-full sm:w-auto">
                <label htmlFor="stu-filter-search" className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Cari Siswa
                </label>
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    id="stu-filter-search"
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari NIS / NISN / Nama..."
                    className="pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 w-full sm:w-56"
                  />
                </div>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
            <span className="text-xs text-slate-500">
              {selectedIds.size > 0
                ? `${selectedIds.size} siswa dipilih`
                : 'Centang baris untuk hapus/ekspor selektif, atau ekspor semua hasil filter'}
            </span>
            <TableExportToolbar
              selectedCount={selectedIds.size}
              onDeleteSelected={caps.canDeleteStudents ? handleBulkDelete : undefined}
              onDownloadTemplate={caps.isAdmin ? handleDownloadTemplate : undefined}
              onExportXlsx={handleExportXlsx}
              onExportXls={handleExportXls}
              onExportWord={(cfg) => {
                const { headers, rows } = buildStudentPrintMatrix();
                exportDatasetToWordDoc({
                  db,
                  title: 'DAFTAR INDUK DATA SISWA',
                  subtitle: `${settings.schoolName} · Total ${exportSourceStudents.length} Siswa`,
                  headers,
                  rows,
                  filename: `Data_Siswa_E-Guru_${getTodayISO()}.doc`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen Word (.doc) Data Siswa diunduh.');
              }}
              onExportPdf={(cfg) => {
                const { headers, rows } = buildStudentPrintMatrix();
                exportDatasetToPdf({
                  db,
                  title: 'DAFTAR INDUK DATA SISWA',
                  subtitle: `${settings.schoolName} · Total ${exportSourceStudents.length} Siswa`,
                  headers,
                  rows,
                  filename: `Data_Siswa_E-Guru_${getTodayISO()}.pdf`,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('success', 'Dokumen PDF Data Siswa diunduh.');
              }}
              onPrint={(cfg) => {
                const { headers, rows } = buildStudentPrintMatrix();
                printDatasetExact({
                  db,
                  title: 'DAFTAR INDUK DATA SISWA',
                  subtitle: `${settings.schoolName} · Total ${exportSourceStudents.length} Siswa`,
                  headers,
                  rows,
                  orientation: cfg.orientation,
                  paperSize: cfg.paperSize,
                });
                onToast('info', 'Menyiapkan tampilan cetak daftar siswa...');
              }}
            />
          </div>
        </div>

        {/* Mobile Card View Daftar Siswa (< 768px) */}
        <div className="md:hidden">
          {filteredStudents.length === 0 ? (
            <div className="px-4 py-10 text-center text-sm text-slate-500">
              Belum ada data siswa yang sesuai filter. Tambahkan siswa baru atau impor dari Excel.
            </div>
          ) : (
            <div className="divide-y divide-slate-100">
              <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                  <input
                    type="checkbox"
                    checked={
                      filteredStudents.length > 0 &&
                      filteredStudents.every((s) => selectedIds.has(s.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua siswa"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                  />
                  <span>Pilih semua ({filteredStudents.length} siswa)</span>
                </label>
              </div>
              {filteredStudents.map((st, idx) => {
                const checked = selectedIds.has(st.id);
                const specialClasses = getClassesForStudent(st, settings.specialClassMemberships).filter(
                  (c) => c !== st.className
                );
                const canEdit = caps.canEditStudents && roleScope.canEditStudentRecord(st);
                return (
                  <div
                    key={st.id}
                    className={`p-4 space-y-2.5 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}
                  >
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="flex items-start gap-2.5 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelectRow(st.id)}
                          aria-label={`Pilih ${st.name}`}
                          className="mt-2 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                        />
                        <PersonAvatar
                          src={st.photo}
                          fallbackSrc={getStudentDummyPhoto(st.gender)}
                          alt={st.name}
                          className="w-10 h-10 rounded-full object-cover object-top border border-slate-200 bg-slate-100 shrink-0"
                        />
                        <div className="min-w-0">
                          <button
                            type="button"
                            onClick={() => setDetailStudent(st)}
                            className="text-left text-sm font-bold text-slate-900 hover:text-indigo-600 hover:underline leading-snug"
                          >
                            {idx + 1}. {st.name}
                          </button>
                          <p className="text-[11px] font-mono-tabular text-slate-500 mt-0.5">
                            NIS: {st.nis}{st.nisn ? ` · NISN: ${st.nisn}` : ''}
                          </p>
                          <div className="flex flex-wrap items-center gap-1.5 mt-1.5">
                            <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 text-[11px] font-bold">
                              {st.className}
                            </span>
                            {specialClasses.map((sp) => (
                              <span
                                key={sp}
                                className="px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-800 text-[10px] font-semibold"
                              >
                                + {sp}
                              </span>
                            ))}
                            <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                              {st.gender} · Absen {st.absentNo || '-'}
                            </span>
                          </div>
                        </div>
                      </div>

                      <span
                        className={`px-2 py-0.5 rounded text-[11px] font-bold shrink-0 ${
                          (st.status || 'Aktif') === 'Aktif'
                            ? 'bg-emerald-50 text-emerald-700'
                            : st.status === 'Lulus'
                            ? 'bg-indigo-50 text-indigo-700'
                            : st.status === 'Pindah'
                            ? 'bg-amber-50 text-amber-700'
                            : 'bg-rose-50 text-rose-700'
                        }`}
                      >
                        {st.status || 'Aktif'}
                      </span>
                    </div>

                    <div className="text-[11px] text-slate-500 pl-6 space-y-0.5">
                      {(st.homeroomTeacher || st.counselorTeacher) && (
                        <p className="truncate">
                          Wali: <strong className="text-slate-700">{st.homeroomTeacher || '-'}</strong>
                          {st.counselorTeacher ? ` · BK: ${st.counselorTeacher}` : ''}
                        </p>
                      )}
                      {st.phone && (
                        <p className="font-mono-tabular truncate">HP: {st.phone}</p>
                      )}
                    </div>

                    {(canEdit || caps.canDeleteStudents) && (
                      <div className="flex flex-wrap items-center gap-2 pt-1">
                        {canEdit && (
                          <button
                            type="button"
                            onClick={() => handleEditClick(st)}
                            className="app-pressable flex-1 min-w-[95px] min-h-[44px] px-3 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 inline-flex items-center justify-center gap-1.5"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                            <span>Edit</span>
                          </button>
                        )}
                        {caps.canDeleteStudents && (
                          <button
                            type="button"
                            onClick={() => handleDeleteClick(st)}
                            className="app-pressable min-h-[44px] px-3.5 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center justify-center gap-1.5"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>Hapus</span>
                          </button>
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
          <table className="w-full text-left border-collapse text-xs sm:text-sm">
            <thead className="sticky top-0 z-20 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
              <tr>
                <th className="sticky left-0 z-30 bg-slate-100 px-3 py-3 w-10 text-center border-r border-slate-200">
                  <input
                    type="checkbox"
                    checked={
                      filteredStudents.length > 0 &&
                      filteredStudents.every((s) => selectedIds.has(s.id))
                    }
                    onChange={toggleSelectAll}
                    aria-label="Pilih semua siswa"
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                </th>
                <th className="px-3 py-3 w-10 text-center">No</th>
                <th className="px-3 py-3 whitespace-nowrap">Foto</th>
                <th className="px-3 py-3 whitespace-nowrap">NIS</th>
                <th className="px-3 py-3 whitespace-nowrap">NISN</th>
                <th className="sticky left-10 z-30 bg-slate-100 px-3 py-3 min-w-[180px] border-r border-slate-200">
                  Nama
                </th>
                <th className="px-3 py-3 whitespace-nowrap">Kelas</th>
                <th className="px-3 py-3 whitespace-nowrap text-center">No Absen</th>
                <th className="px-3 py-3 whitespace-nowrap">Tempat</th>
                <th className="px-3 py-3 whitespace-nowrap">Tanggal Lahir</th>
                <th className="px-3 py-3 whitespace-nowrap">Email</th>
                <th className="px-3 py-3 min-w-[200px]">ALAMAT</th>
                <th className="px-3 py-3 whitespace-nowrap">NO_HP</th>
                <th className="px-3 py-3 whitespace-nowrap text-center">JENIS_KELAMIN</th>
                <th className="px-3 py-3 whitespace-nowrap">Status</th>
                <th className="px-3 py-3 whitespace-nowrap">Wali Kelas</th>
                <th className="px-3 py-3 whitespace-nowrap">Guru BK</th>
                <th className="px-3 py-3 whitespace-nowrap text-center">Tahun Masuk</th>
                <th className="px-3 py-3 whitespace-nowrap text-right">Aksi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredStudents.length === 0 ? (
                <tr>
                  <td colSpan={19} className="px-4 py-10 text-center text-sm text-slate-500">
                    Belum ada data siswa yang sesuai filter. Tambahkan siswa baru atau impor dari Excel.
                  </td>
                </tr>
              ) : (
                filteredStudents.map((st, idx) => {
                  const checked = selectedIds.has(st.id);
                  return (
                  <tr key={st.id} className={`hover:bg-slate-50/80 transition-colors ${checked ? 'bg-indigo-50/40' : ''}`}>
                    <td className="sticky left-0 z-10 bg-white px-3 py-2.5 text-center border-r border-slate-200">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleSelectRow(st.id)}
                        aria-label={`Pilih ${st.name}`}
                        className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                      />
                    </td>
                    <td className="px-3 py-2.5 text-center text-xs text-slate-500 tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="px-3 py-2.5">
                      <PersonAvatar
                        src={st.photo}
                        fallbackSrc={getStudentDummyPhoto(st.gender)}
                        alt={st.name}
                        className="w-8 h-8 rounded-full object-cover object-top border border-slate-200 bg-slate-100"
                      />
                    </td>
                    <td className="px-3 py-2.5 font-mono-tabular text-xs text-slate-700 whitespace-nowrap">
                      {st.nis}
                    </td>
                    <td className="px-3 py-2.5 font-mono-tabular text-xs text-slate-600 whitespace-nowrap">
                      {st.nisn || '-'}
                    </td>
                    <td className="sticky left-10 z-10 bg-white px-3 py-2.5 font-medium text-slate-900 whitespace-nowrap border-r border-slate-200">
                      <button
                        type="button"
                        onClick={() => setDetailStudent(st)}
                        title="Klik untuk melihat detail informasi siswa"
                        className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer"
                      >
                        {st.name}
                      </button>
                    </td>
                    <td className="px-3 py-2.5 font-semibold text-indigo-700 whitespace-nowrap">
                      <div className="flex flex-wrap items-center gap-1">
                        <span>{st.className}</span>
                        {getClassesForStudent(st, settings.specialClassMemberships)
                          .filter((c) => c !== st.className)
                          .map((sp) => (
                            <span
                              key={sp}
                              className="px-1.5 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-800 text-[10px] font-semibold"
                              title={`Terdaftar di kelas khusus ${sp}`}
                            >
                              + {sp}
                            </span>
                          ))}
                      </div>
                    </td>
                    <td className="px-3 py-2.5 text-center font-mono-tabular text-xs">
                      {st.absentNo || '-'}
                    </td>
                    <td className="px-3 py-2.5 text-xs whitespace-nowrap">{st.birthPlace || '-'}</td>
                    <td className="px-3 py-2.5 text-xs font-mono-tabular whitespace-nowrap">
                      {st.birthDate ? formatLongDateId(st.birthDate) : '-'}
                    </td>
                    <td className="px-3 py-2.5 text-xs whitespace-nowrap">{st.email || '-'}</td>
                    <td className="px-3 py-2.5 text-xs">{st.address || '-'}</td>
                    <td className="px-3 py-2.5 text-xs font-mono-tabular whitespace-nowrap">
                      {st.phone || '-'}
                    </td>
                    <td className="px-3 py-2.5 text-center text-xs font-semibold">{st.gender}</td>
                    <td className="px-3 py-2.5 text-xs font-semibold whitespace-nowrap">
                      <span
                        className={
                          (st.status || 'Aktif') === 'Aktif'
                            ? 'text-emerald-700'
                            : st.status === 'Lulus'
                            ? 'text-indigo-700'
                            : st.status === 'Pindah'
                            ? 'text-amber-700'
                            : 'text-rose-700'
                        }
                      >
                        {st.status || 'Aktif'}
                      </span>
                    </td>
                    <td className="px-3 py-2.5 text-xs whitespace-nowrap">
                      {st.homeroomTeacher || '-'}
                    </td>
                    <td className="px-3 py-2.5 text-xs whitespace-nowrap">
                      {st.counselorTeacher || '-'}
                    </td>
                    <td className="px-3 py-2.5 text-center text-xs font-mono-tabular">
                      {st.entryYear || '-'}
                    </td>
                    <td className="px-3 py-2.5 whitespace-nowrap text-right">
                      <div className="inline-flex items-center gap-1.5">
                        {caps.canEditStudents && roleScope.canEditStudentRecord(st) ? (
                          <button
                            type="button"
                            onClick={() => handleEditClick(st)}
                            className="px-2.5 py-1.5 rounded-md border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-100 inline-flex items-center gap-1"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                            Edit
                          </button>
                        ) : (
                          <span className="text-[11px] text-slate-400">Baca-saja</span>
                        )}
                        {caps.canDeleteStudents && (
                          <button
                            type="button"
                            onClick={() => handleDeleteClick(st)}
                            className="px-2.5 py-1.5 rounded-md border border-rose-200 text-xs font-medium text-rose-700 bg-rose-50/60 hover:bg-rose-100 inline-flex items-center gap-1"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            Hapus
                          </button>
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
        title={editingId ? 'Edit Data Siswa Lengkap' : 'Tambah Siswa Baru'}
        subtitle="Lengkapi identitas NIS, NISN, biodata kelahiran, kontak, wali kelas, guru BK, dan foto siswa"
        maxWidthClass="max-w-5xl"
        onClose={() => {
          clearFormDraft(draftStorageKey);
          setFormModalOpen(false);
          resetForm();
        }}
      >
        <form onSubmit={handleSubmitStudent} className="p-4 sm:p-5 space-y-5">
          {/* Row 1: NIS, NISN, Nama, Kelas */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <div>
              <label htmlFor="st-nis" className="block text-xs font-semibold text-slate-700 mb-1.5">
                NIS <span className="text-rose-600">*</span>
              </label>
              <input
                id="st-nis"
                type="text"
                disabled={!caps.isAdmin}
                value={nis}
                onChange={(e) => setNis(e.target.value)}
                placeholder="25001"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
              />
            </div>

            <div>
              <label htmlFor="st-nisn" className="block text-xs font-semibold text-slate-700 mb-1.5">
                NISN
              </label>
              <input
                id="st-nisn"
                type="text"
                disabled={!caps.isAdmin}
                value={nisn}
                onChange={(e) => setNisn(e.target.value)}
                placeholder="0091234501"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
              />
            </div>

            <div className="lg:col-span-2">
              <label htmlFor="st-name" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Nama Lengkap <span className="text-rose-600">*</span>
              </label>
              <input
                id="st-name"
                type="text"
                value={name}
                onChange={(e) => setName(e.target.value)}
                placeholder="Nama lengkap sesuai ijazah/rapor"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-class" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Kelas <span className="text-rose-600">*</span>
              </label>
              <select
                id="st-class"
                disabled={!caps.isAdmin}
                value={className}
                onChange={(e) => setClassName(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
              >
                <option value="">--Pilih Kelas--</option>
                {classOptions.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Row 2: No Absen, Jenis Kelamin, Tempat Lahir, Tanggal Lahir, Tahun Masuk */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <div>
              <label htmlFor="st-absen" className="block text-xs font-semibold text-slate-700 mb-1.5">
                No Absen
              </label>
              <input
                id="st-absen"
                type="text"
                value={absentNo}
                onChange={(e) => setAbsentNo(e.target.value)}
                placeholder="01"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-gender" className="block text-xs font-semibold text-slate-700 mb-1.5">
                JENIS_KELAMIN
              </label>
              <select
                id="st-gender"
                value={gender}
                onChange={(e) => setGender(e.target.value as 'L' | 'P' | '')}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Jenis Kelamin--</option>
                <option value="L">Laki-laki (L)</option>
                <option value="P">Perempuan (P)</option>
              </select>
            </div>

            <div>
              <label htmlFor="st-bplace" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Tempat Lahir
              </label>
              <input
                id="st-bplace"
                type="text"
                value={birthPlace}
                onChange={(e) => setBirthPlace(e.target.value)}
                placeholder="Contoh: Kudus"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-bdate" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Tanggal Lahir
              </label>
              <input
                id="st-bdate"
                type="date"
                value={birthDate}
                onChange={(e) => setBirthDate(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-entry" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Tahun Masuk
              </label>
              <input
                id="st-entry"
                type="text"
                value={entryYear}
                onChange={(e) => setEntryYear(e.target.value)}
                placeholder="2025"
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>
          </div>

          {/* Row 3: Email, NO_HP, ALAMAT, Status */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <div>
              <label htmlFor="st-email" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Email
              </label>
              <input
                id="st-email"
                type="email"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="siswa@sekolah.sch.id"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-phone" className="block text-xs font-semibold text-slate-700 mb-1.5">
                NO_HP
              </label>
              <input
                id="st-phone"
                type="text"
                value={phone}
                onChange={(e) => setPhone(e.target.value)}
                placeholder="0857..."
                className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div className="lg:col-span-2">
              <label htmlFor="st-address" className="block text-xs font-semibold text-slate-700 mb-1.5">
                ALAMAT
              </label>
              <input
                id="st-address"
                type="text"
                value={address}
                onChange={(e) => setAddress(e.target.value)}
                placeholder="Alamat tempat tinggal siswa"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>

            <div>
              <label htmlFor="st-status" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Status
              </label>
              <select
                id="st-status"
                value={status}
                onChange={(e) => setStatus(e.target.value as StudentStatus | '')}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Status--</option>
                {STUDENT_STATUS_OPTIONS.map((opt) => (
                  <option key={opt} value={opt}>
                    {opt}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Row 4: Wali Kelas, Guru BK, Foto */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 items-start">
            <div>
              <label htmlFor="st-wali" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Wali Kelas
              </label>
              <input
                id="st-wali"
                list="student-wali-options"
                disabled={!caps.isAdmin}
                value={homeroomTeacher}
                onChange={(e) => setHomeroomTeacher(e.target.value)}
                placeholder="Pilih atau ketik nama Wali Kelas"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
              />
            </div>

            <div>
              <label htmlFor="st-bk" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Guru BK
              </label>
              <input
                id="st-bk"
                list="student-bk-options"
                disabled={!caps.isAdmin}
                value={counselorTeacher}
                onChange={(e) => setCounselorTeacher(e.target.value)}
                placeholder="Pilih atau ketik nama Guru BK"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-500"
              />
            </div>

            <datalist id="student-wali-options">
              {waliOptions.map((nameItem) => (
                <option key={nameItem} value={nameItem} />
              ))}
            </datalist>

            <datalist id="student-bk-options">
              {bkOptions.map((nameItem) => (
                <option key={nameItem} value={nameItem} />
              ))}
            </datalist>

            <div className="sm:col-span-2">
              <label htmlFor="st-photo-url" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Foto Siswa (Link Google Drive / Unggah File)
              </label>
              <div className="flex items-center gap-3">
                <PersonAvatar
                  src={photo}
                  fallbackSrc={getStudentDummyPhoto(gender === 'P' ? 'P' : 'L')}
                  alt={name || 'Preview foto siswa'}
                  className="w-11 h-11 rounded-xl object-cover object-top border border-slate-200 bg-slate-100 shrink-0"
                />
                <div className="flex-1 flex flex-wrap items-center gap-2 min-w-0">
                  <input
                    id="st-photo-url"
                    type="text"
                    value={photo.startsWith('data:') ? '' : photo}
                    onChange={(e) => setPhoto(e.target.value)}
                    placeholder={
                      photo.startsWith('data:')
                        ? 'Foto file lokal terunggah (tempel link Drive untuk mengganti)'
                        : 'Tempel link Google Drive / URL foto...'
                    }
                    className="w-full sm:flex-1 sm:min-w-[180px] px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                  <label className="app-pressable min-h-[44px] sm:min-h-0 cursor-pointer px-3 py-2 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5 whitespace-nowrap">
                    <ImagePlus className="w-4 h-4 text-indigo-600" />
                    <span>{photo ? 'Ganti File' : 'Unggah'}</span>
                    <input type="file" accept="image/*" className="hidden" onChange={handlePhotoUpload} />
                  </label>
                  {photo && (
                    <button
                      type="button"
                      onClick={() => {
                        setPhoto('');
                        onToast('info', 'Foto siswa dihapus dari pratinjau.');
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
                  : 'Belum ada foto terunggah — otomatis menampilkan foto dummy sesuai jenis kelamin.'}
              </p>
            </div>
          </div>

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
            {caps.isAdmin && (
              <button
                type="button"
                onClick={resetForm}
                className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
              >
                Reset Form
              </button>
            )}
            <button
              type="submit"
              className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2 w-full sm:w-auto"
            >
              <UserPlus className="w-4 h-4" />
              {editingId ? 'Simpan Perubahan Siswa' : 'Tambahkan Siswa'}
            </button>
          </div>
        </form>
      </FormModal>

      <FormModal
        open={importModalOpen}
        title="Impor Massal & Template Data Siswa"
        subtitle="Mendukung format 16 kolom lengkap maupun format ringkas 4 kolom"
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
              Unduh Template 16 Kolom (.xlsx)
            </button>
            <div>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportFile}
                className="hidden"
                id="student-file-upload"
              />
              <label
                htmlFor="student-file-upload"
                className="app-pressable min-h-[44px] sm:min-h-0 cursor-pointer px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-2 transition-colors whitespace-nowrap"
              >
                <Upload className="w-3.5 h-3.5" />
                Unggah File CSV / Excel
              </label>
            </div>
          </div>

          <textarea
            id="paste-students"
            rows={5}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            placeholder={'Tempel baris data dari Excel / Spreadsheet di sini (Tab-separated atau CSV)...'}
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
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto"
            >
              <Plus className="w-4 h-4" />
              Proses Impor Teks
            </button>
          </div>
        </div>
      </FormModal>

      {onUpdateSettings && (
        <SpecialClassModal
          open={specialModalOpen}
          onClose={() => setSpecialModalOpen(false)}
          students={students}
          teachers={teachers}
          settings={settings}
          onUpdateSettings={onUpdateSettings}
          onBatchUpdateTeachers={onBatchUpdateTeachers}
          onToast={onToast}
          initialClassName={
            classFilter && isSpecialClass(classFilter, settings.specialClassMemberships)
              ? classFilter
              : undefined
          }
        />
      )}

      <StudentDetailModal
        student={detailStudent}
        db={db}
        onClose={() => setDetailStudent(null)}
        onEdit={caps.canEditStudents ? handleEditClick : undefined}
      />
    </div>
  );
}
