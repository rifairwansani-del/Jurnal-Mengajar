import React, { useEffect, useMemo, useState } from 'react';
import {
  BookOpen,
  Check,
  Layers,
  Pencil,
  Plus,
  Search,
  Trash2,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import { Student, SystemSettings, Teacher } from '../types';
import {
  assignClassToTeacherSubject,
  compareClassNames,
  compareStudentsByClassAndAbsent,
  getTeachersAssignedToClass,
  getTeacherSubjects,
  isNonTeachingSubjectLabel,
  normalizeSpecialClassMemberships,
  removeClassFromTeacher,
  renameClassInTeacher,
} from '../utils/portalHelpers';
import { FormModal } from './FormModal';

interface SpecialClassModalProps {
  open: boolean;
  onClose: () => void;
  students: Student[];
  teachers?: Teacher[];
  settings: SystemSettings;
  onUpdateSettings: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onBatchUpdateTeachers?: (teachers: Teacher[]) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  initialClassName?: string;
}

export function SpecialClassModal({
  open,
  onClose,
  students,
  teachers = [],
  settings,
  onUpdateSettings,
  onBatchUpdateTeachers,
  onToast,
  initialClassName,
}: SpecialClassModalProps) {
  const [draftMemberships, setDraftMemberships] = useState<Record<string, string[]>>({});
  const [draftTeachers, setDraftTeachers] = useState<Teacher[]>([]);
  const [activeClass, setActiveClass] = useState<string>('');
  const [newClassName, setNewClassName] = useState<string>('');
  const [renamingClass, setRenamingClass] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState<string>('');
  const [originFilter, setOriginFilter] = useState<string>('ALL');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [selectedTeacherIdForAssign, setSelectedTeacherIdForAssign] = useState<string>('');
  const [assignSubjectInput, setAssignSubjectInput] = useState<string>('');

  useEffect(() => {
    if (!open) return;
    const normalized = normalizeSpecialClassMemberships(settings.specialClassMemberships);
    if (
      initialClassName &&
      initialClassName.trim() &&
      !normalized[initialClassName.trim()]
    ) {
      normalized[initialClassName.trim()] = [];
    }
    setDraftMemberships(normalized);
    setDraftTeachers(teachers);
    const keys = Object.keys(normalized).sort(compareClassNames);
    if (initialClassName && normalized[initialClassName.trim()]) {
      setActiveClass(initialClassName.trim());
    } else {
      setActiveClass(keys[0] || '');
    }
    setNewClassName('');
    setRenamingClass(null);
    setRenameValue('');
    setOriginFilter('ALL');
    setSearchQuery('');
    setSelectedTeacherIdForAssign('');
    setAssignSubjectInput('');
  }, [open, initialClassName, settings.specialClassMemberships, teachers]);

  const specialClassNames = useMemo(
    () => Object.keys(draftMemberships).sort(compareClassNames),
    [draftMemberships]
  );

  // Master classes that have 0 home students and aren't special classes yet (e.g. "TKA" added in Master Daftar Kelas)
  const emptyMasterSuggestions = useMemo(() => {
    const homeClassSet = new Set(students.map((s) => s.className).filter(Boolean));
    return settings.masterClasses
      .filter((cls) => cls && !draftMemberships[cls] && !homeClassSet.has(cls))
      .sort(compareClassNames);
  }, [settings.masterClasses, students, draftMemberships]);

  const originClassOptions = useMemo(() => {
    const set = new Set<string>();
    students.forEach((s) => {
      if (s.className) set.add(s.className);
    });
    return Array.from(set).sort(compareClassNames);
  }, [students]);

  const sortedAllStudents = useMemo(
    () => [...students].sort(compareStudentsByClassAndAbsent),
    [students]
  );

  const activeMemberSet = useMemo(() => {
    const ids = activeClass ? draftMemberships[activeClass] || [] : [];
    return new Set(ids);
  }, [activeClass, draftMemberships]);

  const assignedTeachersForActive = useMemo(
    () => (activeClass ? getTeachersAssignedToClass(draftTeachers, activeClass) : []),
    [draftTeachers, activeClass]
  );

  const sortedTeachers = useMemo(
    () => [...draftTeachers].sort((a, b) => a.name.localeCompare(b.name, 'id')),
    [draftTeachers]
  );

  const assignSubjectSuggestions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    const pushUnique = (val: string) => {
      const clean = val.trim();
      if (!clean || isNonTeachingSubjectLabel(clean)) return;
      const lower = clean.toLowerCase();
      if (seen.has(lower)) return;
      seen.add(lower);
      list.push(clean);
    };
    if (selectedTeacherIdForAssign) {
      const selectedTeacher = draftTeachers.find((t) => t.id === selectedTeacherIdForAssign);
      if (selectedTeacher) {
        getTeacherSubjects(selectedTeacher).forEach(pushUnique);
      }
    }
    settings.masterSubjects.forEach(pushUnique);
    draftTeachers.forEach((t) => getTeacherSubjects(t).forEach(pushUnique));
    return list;
  }, [selectedTeacherIdForAssign, draftTeachers, settings.masterSubjects]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return sortedAllStudents.filter((st) => {
      if (originFilter !== 'ALL' && st.className !== originFilter) return false;
      if (q) {
        return (
          st.name.toLowerCase().includes(q) ||
          st.nis.toLowerCase().includes(q) ||
          (st.nisn || '').toLowerCase().includes(q) ||
          st.className.toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [sortedAllStudents, originFilter, searchQuery]);

  const handleCreateSpecialClass = (targetName?: string) => {
    const clean = (targetName ?? newClassName).trim().slice(0, 64);
    if (!clean) {
      onToast('info', 'Masukkan nama kelas khusus terlebih dahulu (mis. TKA).');
      return;
    }
    const duplicate = Object.keys(draftMemberships).find(
      (k) => k.toLowerCase() === clean.toLowerCase()
    );
    if (duplicate) {
      setActiveClass(duplicate);
      setNewClassName('');
      onToast('info', `Kelas khusus "${duplicate}" sudah ada dan dipilih.`);
      return;
    }
    if (Object.keys(draftMemberships).length >= 40) {
      onToast('error', 'Maksimal 40 kelas khusus yang dapat dikonfigurasi.');
      return;
    }
    setDraftMemberships((prev) => ({ ...prev, [clean]: [] }));
    setActiveClass(clean);
    if (!targetName) setNewClassName('');
  };

  const handleCommitRename = (oldName: string) => {
    const nextName = renameValue.trim().slice(0, 64);
    if (!nextName || nextName === oldName) {
      setRenamingClass(null);
      return;
    }
    const conflict = Object.keys(draftMemberships).find(
      (k) => k !== oldName && k.toLowerCase() === nextName.toLowerCase()
    );
    if (conflict) {
      onToast('error', `Nama kelas "${conflict}" sudah digunakan.`);
      return;
    }
    setDraftMemberships((prev) => {
      const next: Record<string, string[]> = {};
      Object.entries(prev).forEach(([k, v]) => {
        next[k === oldName ? nextName : k] = v;
      });
      return next;
    });
    setDraftTeachers((prev) => prev.map((t) => renameClassInTeacher(t, oldName, nextName).teacher));
    if (activeClass === oldName) setActiveClass(nextName);
    setRenamingClass(null);
  };

  const handleDeleteSpecialClass = (cls: string) => {
    setDraftMemberships((prev) => {
      const next = { ...prev };
      delete next[cls];
      const remaining = Object.keys(next).sort(compareClassNames);
      if (activeClass === cls) {
        setActiveClass(remaining[0] || '');
      }
      return next;
    });
    setDraftTeachers((prev) => prev.map((t) => removeClassFromTeacher(t, cls).teacher));
    onToast('info', `Kelompok kelas khusus "${cls}" dihapus dari daftar (siswa kelas reguler tetap aman).`);
  };

  const handleSelectTeacherForAssign = (teacherId: string) => {
    setSelectedTeacherIdForAssign(teacherId);
    const target = draftTeachers.find((t) => t.id === teacherId);
    if (!target) return;
    const teachingSubjs = getTeacherSubjects(target).filter((s) => !isNonTeachingSubjectLabel(s));
    if (teachingSubjs.length > 0) {
      setAssignSubjectInput(teachingSubjs[0]);
    } else if (!assignSubjectInput && settings.masterSubjects.length > 0) {
      setAssignSubjectInput(settings.masterSubjects[0]);
    }
  };

  const handleAssignTeacherToClass = () => {
    if (!activeClass) return;
    const teacher = draftTeachers.find((t) => t.id === selectedTeacherIdForAssign);
    if (!teacher) {
      onToast('error', 'Pilih guru pengampu terlebih dahulu.');
      return;
    }
    const subj = assignSubjectInput.trim();
    if (!subj || isNonTeachingSubjectLabel(subj)) {
      onToast('error', 'Masukkan atau pilih mata pelajaran yang diampu.');
      return;
    }
    const res = assignClassToTeacherSubject(teacher, subj, activeClass, true);
    if (!res.changed) {
      onToast('info', `${teacher.name} sudah terhubung pada ${subj} di kelas ${activeClass}.`);
      return;
    }
    setDraftTeachers((prev) => prev.map((t) => (t.id === teacher.id ? res.teacher : t)));
    onToast('success', `${teacher.name} (${subj}) dikaitkan ke kelas khusus ${activeClass}.`);
  };

  const handleRemoveTeacherSubjectFromClass = (teacherId: string, subjectName: string) => {
    if (!activeClass) return;
    const teacher = draftTeachers.find((t) => t.id === teacherId);
    if (!teacher) return;
    const res = assignClassToTeacherSubject(teacher, subjectName, activeClass, false);
    if (!res.changed) return;
    setDraftTeachers((prev) => prev.map((t) => (t.id === teacherId ? res.teacher : t)));
  };

  const toggleStudentMember = (studentId: string) => {
    if (!activeClass) return;
    setDraftMemberships((prev) => {
      const current = prev[activeClass] || [];
      const exists = current.includes(studentId);
      if (!exists && current.length >= 150) {
        onToast('error', 'Maksimal 150 siswa per kelas khusus.');
        return prev;
      }
      const nextIds = exists
        ? current.filter((id) => id !== studentId)
        : [...current, studentId];
      return { ...prev, [activeClass]: nextIds };
    });
  };

  const handleSelectAllFiltered = () => {
    if (!activeClass || filteredStudents.length === 0) return;
    setDraftMemberships((prev) => {
      const current = new Set(prev[activeClass] || []);
      let limitHit = false;
      for (const st of filteredStudents) {
        if (current.size >= 150) {
          limitHit = true;
          break;
        }
        current.add(st.id);
      }
      if (limitHit) {
        onToast('info', 'Sebagian siswa dibatasi hingga maksimal 150 siswa per kelas khusus.');
      }
      return { ...prev, [activeClass]: Array.from(current) };
    });
  };

  const handleClearActiveMembers = () => {
    if (!activeClass) return;
    setDraftMemberships((prev) => ({ ...prev, [activeClass]: [] }));
  };

  const handleClearFilteredMembers = () => {
    if (!activeClass || filteredStudents.length === 0) return;
    const filteredSet = new Set(filteredStudents.map((s) => s.id));
    setDraftMemberships((prev) => ({
      ...prev,
      [activeClass]: (prev[activeClass] || []).filter((id) => !filteredSet.has(id)),
    }));
  };

  const handleSave = () => {
    const cleaned = normalizeSpecialClassMemberships(draftMemberships);
    const specialKeys = Object.keys(cleaned);

    const originalMap = new Map(teachers.map((t) => [t.id, t]));
    const changedTeachers = draftTeachers.filter((dt) => {
      const orig = originalMap.get(dt.id);
      return !orig || JSON.stringify(orig) !== JSON.stringify(dt);
    });

    const assignedSubjects = Array.from(
      new Set(
        changedTeachers.flatMap((t) =>
          getTeacherSubjects(t).filter((s) => !isNonTeachingSubjectLabel(s))
        )
      )
    );

    onUpdateSettings((prev) => {
      const mergedClasses = Array.from(
        new Set([...prev.masterClasses, ...specialKeys])
      )
        .filter(Boolean)
        .slice(0, 100);
      const mergedSubjects = Array.from(
        new Set([...prev.masterSubjects, ...assignedSubjects])
      )
        .filter(Boolean)
        .slice(0, 100);

      return {
        ...prev,
        masterClasses: mergedClasses,
        masterSubjects: mergedSubjects,
        specialClassMemberships: cleaned,
      };
    });

    if (onBatchUpdateTeachers && changedTeachers.length > 0) {
      onBatchUpdateTeachers(changedTeachers);
    }

    onToast(
      'success',
      changedTeachers.length > 0
        ? `Pengaturan ${specialKeys.length} kelas khusus & ${changedTeachers.length} data guru pengampu berhasil disinkronkan.`
        : specialKeys.length > 0
        ? `Pengaturan ${specialKeys.length} kelas khusus berhasil disimpan.`
        : 'Pengaturan kelas khusus berhasil disimpan.'
    );
    onClose();
  };

  const allFilteredSelected =
    filteredStudents.length > 0 &&
    filteredStudents.every((s) => activeMemberSet.has(s.id));

  return (
    <FormModal
      open={open}
      title="Kelola Kelas Khusus (TKA / Pendampingan)"
      subtitle="Pilih siswa dari berbagai kelas reguler tanpa menduplikasi atau mengurangi jumlah siswa kelas asalnya"
      maxWidthClass="max-w-5xl"
      onClose={onClose}
    >
      <div className="p-5 space-y-4">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
          {/* Left Panel: Daftar Kelas Khusus */}
          <div className="lg:col-span-4 border border-slate-200 rounded-xl bg-slate-50/60 p-4 flex flex-col gap-3">
            <div>
              <h3 className="text-xs font-bold uppercase tracking-wide text-slate-700 flex items-center gap-1.5">
                <Layers className="w-3.5 h-3.5 text-indigo-600" />
                <span>Daftar Kelas Khusus</span>
              </h3>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Buat kelas pendampingan (mis. TKA, OSN) lalu centang pesertanya.
              </p>
            </div>

            <div className="flex items-center gap-2">
              <input
                type="text"
                value={newClassName}
                onChange={(e) => setNewClassName(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleCreateSpecialClass();
                  }
                }}
                placeholder="Nama kelas (mis. TKA)"
                className="flex-1 min-w-0 px-3 py-2 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              />
              <button
                type="button"
                onClick={() => handleCreateSpecialClass()}
                className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1 shrink-0"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Buat</span>
              </button>
            </div>

            {emptyMasterSuggestions.length > 0 && (
              <div className="rounded-lg border border-indigo-200/80 bg-indigo-50/50 p-2.5 space-y-1.5">
                <p className="text-[11px] font-semibold text-indigo-800">
                  Kelas dari Master Daftar tanpa siswa tetap:
                </p>
                <div className="flex flex-wrap gap-1.5">
                  {emptyMasterSuggestions.map((cls) => (
                    <button
                      key={cls}
                      type="button"
                      onClick={() => handleCreateSpecialClass(cls)}
                      className="min-h-[36px] px-2.5 py-1 rounded-md border border-indigo-200 bg-white hover:bg-indigo-100 text-[11px] font-semibold text-indigo-700 inline-flex items-center gap-1"
                    >
                      <Plus className="w-3 h-3" />
                      <span>Aktifkan {cls}</span>
                    </button>
                  ))}
                </div>
              </div>
            )}

            <div className="space-y-1.5 max-h-[300px] overflow-y-auto table-scroll pr-0.5">
              {specialClassNames.length === 0 ? (
                <div className="border border-dashed border-slate-300 rounded-lg p-5 text-center text-xs text-slate-500 bg-white">
                  Belum ada kelas khusus. Ketik nama kelas seperti <strong>TKA</strong> di atas lalu klik <strong>Buat</strong>.
                </div>
              ) : (
                specialClassNames.map((cls) => {
                  const count = (draftMemberships[cls] || []).length;
                  const isSelected = activeClass === cls;
                  return (
                    <div
                      key={cls}
                      className={`rounded-lg border px-3 py-2 flex items-center justify-between gap-2 transition-colors ${
                        isSelected
                          ? 'bg-indigo-50 border-indigo-300 text-indigo-900'
                          : 'bg-white border-slate-200 hover:bg-slate-50 text-slate-800'
                      }`}
                    >
                      {renamingClass === cls ? (
                        <div className="flex items-center gap-1 flex-1 min-w-0">
                          <input
                            type="text"
                            value={renameValue}
                            onChange={(e) => setRenameValue(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                handleCommitRename(cls);
                              } else if (e.key === 'Escape') {
                                setRenamingClass(null);
                              }
                            }}
                            autoFocus
                            className="flex-1 min-w-0 px-2 py-1 text-xs border border-indigo-400 rounded bg-white focus:outline-none"
                          />
                          <button
                            type="button"
                            onClick={() => handleCommitRename(cls)}
                            className="min-w-[38px] min-h-[38px] sm:min-w-0 sm:min-h-0 flex items-center justify-center sm:p-1 text-emerald-700 hover:bg-emerald-50 rounded"
                            aria-label="Simpan nama kelas"
                          >
                            <Check className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setRenamingClass(null)}
                            className="min-w-[38px] min-h-[38px] sm:min-w-0 sm:min-h-0 flex items-center justify-center sm:p-1 text-slate-500 hover:bg-slate-100 rounded"
                            aria-label="Batal ubah nama"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ) : (
                        <>
                          <button
                            type="button"
                            onClick={() => setActiveClass(cls)}
                            className="flex-1 min-w-0 min-h-[36px] text-left flex items-center justify-between gap-2"
                          >
                            <span className="text-xs sm:text-sm font-semibold truncate">
                              {cls}
                            </span>
                            <span className="text-[11px] font-mono-tabular px-2 py-0.5 rounded bg-white border border-slate-200 text-slate-700 shrink-0">
                              {count} siswa
                            </span>
                          </button>
                          <div className="flex items-center gap-0.5 shrink-0">
                            <button
                              type="button"
                              onClick={() => {
                                setRenamingClass(cls);
                                setRenameValue(cls);
                              }}
                              className="min-w-[38px] min-h-[38px] sm:min-w-0 sm:min-h-0 flex items-center justify-center sm:p-1 rounded text-slate-500 hover:text-slate-800 hover:bg-white"
                              aria-label={`Ubah nama ${cls}`}
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteSpecialClass(cls)}
                              className="min-w-[38px] min-h-[38px] sm:min-w-0 sm:min-h-0 flex items-center justify-center sm:p-1 rounded text-rose-600 hover:bg-rose-50"
                              aria-label={`Hapus kelas khusus ${cls}`}
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </>
                      )}
                    </div>
                  );
                })
              )}
            </div>
          </div>

          {/* Right Panel: Picker Siswa dari Kelas Reguler */}
          <div className="lg:col-span-8 border border-slate-200 rounded-xl bg-white overflow-hidden flex flex-col">
            {!activeClass ? (
              <div className="p-10 text-center text-sm text-slate-500 flex-1 flex flex-col items-center justify-center gap-2">
                <Users className="w-8 h-8 text-slate-300" />
                <p className="font-medium text-slate-700">
                  Pilih atau buat kelas khusus di panel kiri
                </p>
                <p className="text-xs text-slate-500 max-w-md">
                  Setelah kelas khusus dibuat (misalnya TKA), Anda dapat memilih siswa dari berbagai kelas reguler secara bebas tanpa menambah atau mengurangi siswa kelas asalnya.
                </p>
              </div>
            ) : (
              <>
                <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-bold text-slate-900 flex items-center gap-1.5">
                        <UserCheck className="w-4 h-4 text-indigo-600" />
                        <span>Peserta Kelas Khusus: {activeClass}</span>
                      </h3>
                      <p className="text-[11px] text-slate-500 mt-0.5">
                        Siswa terpilih tetap berada di kelas asalnya &amp; otomatis tampil pada Jurnal, Nilai, dan Laporan kelas {activeClass}.
                      </p>
                    </div>
                    <span className="px-2.5 py-1 rounded-lg bg-indigo-600 text-white text-xs font-semibold tabular-nums">
                      {activeMemberSet.size} siswa terpilih
                    </span>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <select
                      value={originFilter}
                      onChange={(e) => setOriginFilter(e.target.value)}
                      aria-label="Filter kelas asal siswa"
                      className="w-full sm:w-auto px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    >
                      <option value="ALL">Semua Kelas Asal ({students.length})</option>
                      {originClassOptions.map((c) => (
                        <option key={c} value={c}>
                          Kelas Asal {c}
                        </option>
                      ))}
                    </select>

                    <div className="relative flex-1 min-w-[160px]">
                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                      <input
                        type="text"
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        placeholder="Cari nama, NIS, NISN, atau kelas..."
                        className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                      />
                    </div>

                    <button
                      type="button"
                      onClick={allFilteredSelected ? handleClearFilteredMembers : handleSelectAllFiltered}
                      disabled={filteredStudents.length === 0}
                      className="min-h-[40px] sm:min-h-0 px-2.5 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 disabled:opacity-50 text-xs font-semibold text-indigo-700 whitespace-nowrap"
                    >
                      {allFilteredSelected
                        ? `Lepas Terfilter (${filteredStudents.length})`
                        : `Pilih Semua Terfilter (${filteredStudents.length})`}
                    </button>

                    <button
                      type="button"
                      onClick={handleClearActiveMembers}
                      disabled={activeMemberSet.size === 0}
                      className="min-h-[40px] sm:min-h-0 px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 disabled:opacity-50 text-xs font-medium text-slate-600 whitespace-nowrap"
                    >
                      Kosongkan
                    </button>
                  </div>

                  {teachers.length > 0 && (
                    <div className="pt-2.5 border-t border-slate-200/80 space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="text-[11px] font-bold text-slate-700 inline-flex items-center gap-1.5">
                          <BookOpen className="w-3.5 h-3.5 text-indigo-600" />
                          <span>Guru Pengampu &amp; Mata Pelajaran ({activeClass})</span>
                        </span>
                        <span className="text-[11px] text-slate-500">
                          {assignedTeachersForActive.length} guru terhubung
                        </span>
                      </div>

                      {assignedTeachersForActive.length > 0 && (
                        <div className="flex flex-wrap gap-1.5">
                          {assignedTeachersForActive.flatMap(({ teacher, subjects }) =>
                            subjects.map((subj) => (
                              <span
                                key={`${teacher.id}-${subj}`}
                                className="inline-flex items-center gap-1.5 px-2 py-1 rounded-md border border-indigo-200 bg-indigo-50 text-indigo-800 text-[11px] font-medium"
                              >
                                <span className="font-semibold">{teacher.name}</span>
                                <span className="text-indigo-600">({subj})</span>
                                <button
                                  type="button"
                                  onClick={() => handleRemoveTeacherSubjectFromClass(teacher.id, subj)}
                                  className="text-indigo-500 hover:text-rose-600 p-0.5 rounded"
                                  aria-label={`Lepas ${teacher.name} (${subj}) dari ${activeClass}`}
                                  title="Lepas guru dari kelas khusus ini"
                                >
                                  <X className="w-3 h-3" />
                                </button>
                              </span>
                            ))
                          )}
                        </div>
                      )}

                      <div className="flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center gap-2">
                        <select
                          value={selectedTeacherIdForAssign}
                          onChange={(e) => handleSelectTeacherForAssign(e.target.value)}
                          aria-label="Pilih guru pengampu kelas khusus"
                          className="w-full sm:flex-1 sm:min-w-[160px] px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        >
                          <option value="">--Pilih Guru Pengampu--</option>
                          {sortedTeachers.map((t) => (
                            <option key={t.id} value={t.id}>
                              {t.name}
                            </option>
                          ))}
                        </select>
                        <input
                          type="text"
                          list="special-class-subject-suggestions"
                          value={assignSubjectInput}
                          onChange={(e) => setAssignSubjectInput(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              handleAssignTeacherToClass();
                            }
                          }}
                          placeholder="Mata pelajaran (mis. Matematika)"
                          className="w-full sm:w-48 px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        />
                        <datalist id="special-class-subject-suggestions">
                          {assignSubjectSuggestions.map((subj) => (
                            <option key={subj} value={subj} />
                          ))}
                        </datalist>
                        <button
                          type="button"
                          onClick={handleAssignTeacherToClass}
                          className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1 whitespace-nowrap"
                        >
                          <Plus className="w-3.5 h-3.5" />
                          <span>Kaitkan Guru</span>
                        </button>
                      </div>
                    </div>
                  )}
                </div>

                <div className="max-h-[340px] overflow-y-auto table-scroll">
                  {/* Mobile Checklist Cards */}
                  <div className="md:hidden divide-y divide-slate-100">
                    {filteredStudents.length === 0 ? (
                      <div className="px-4 py-8 text-center text-xs text-slate-400">
                        Tidak ada siswa yang sesuai pencarian/filter.
                      </div>
                    ) : (
                      filteredStudents.map((st) => {
                        const checked = activeMemberSet.has(st.id);
                        return (
                          <button
                            key={st.id}
                            type="button"
                            onClick={() => toggleStudentMember(st.id)}
                            className={`w-full px-3.5 py-3 text-left flex items-center gap-3 transition-colors ${
                              checked ? 'bg-indigo-50/80' : 'bg-white hover:bg-slate-50'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              readOnly
                              aria-label={`Pilih ${st.name} ke ${activeClass}`}
                              className="rounded border-slate-300 text-indigo-600 pointer-events-none shrink-0"
                            />
                            <div className="min-w-0 flex-1">
                              <p className="text-sm font-semibold text-slate-900 truncate">{st.name}</p>
                              <p className="text-[11px] font-mono-tabular text-slate-500">
                                NIS {st.nis || '-'} · Kelas {st.className} · {st.status || 'Aktif'}
                              </p>
                            </div>
                          </button>
                        );
                      })
                    )}
                  </div>

                  {/* Desktop Table */}
                  <table className="hidden md:table w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                      <tr>
                        <th className="px-3 py-2.5 w-10 text-center">Pilih</th>
                        <th className="px-3 py-2.5 whitespace-nowrap">NIS</th>
                        <th className="px-3 py-2.5">Nama Siswa</th>
                        <th className="px-3 py-2.5 whitespace-nowrap">Kelas Asal</th>
                        <th className="px-3 py-2.5 whitespace-nowrap">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredStudents.length === 0 ? (
                        <tr>
                          <td colSpan={5} className="px-4 py-8 text-center text-slate-400">
                            Tidak ada siswa yang sesuai pencarian/filter.
                          </td>
                        </tr>
                      ) : (
                        filteredStudents.map((st) => {
                          const checked = activeMemberSet.has(st.id);
                          return (
                            <tr
                              key={st.id}
                              onClick={() => toggleStudentMember(st.id)}
                              className={`cursor-pointer transition-colors ${
                                checked ? 'bg-indigo-50/70 hover:bg-indigo-50' : 'hover:bg-slate-50'
                              }`}
                            >
                              <td className="px-3 py-2 text-center" onClick={(e) => e.stopPropagation()}>
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  onChange={() => toggleStudentMember(st.id)}
                                  aria-label={`Pilih ${st.name} ke ${activeClass}`}
                                  className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                                />
                              </td>
                              <td className="px-3 py-2 font-mono-tabular text-slate-600 whitespace-nowrap">
                                {st.nis}
                              </td>
                              <td className="px-3 py-2 font-medium text-slate-900">
                                {st.name}
                              </td>
                              <td className="px-3 py-2 whitespace-nowrap">
                                <span className="inline-block px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-semibold">
                                  {st.className}
                                </span>
                              </td>
                              <td className="px-3 py-2 text-slate-600 whitespace-nowrap">
                                {st.status || 'Aktif'}
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </>
            )}
          </div>
        </div>

        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pt-3 border-t border-slate-200">
          <p className="text-[11px] text-slate-500">
            Data kelas khusus disimpan di pengaturan sistem dan tidak mengubah kelas induk siswa.
          </p>
          <div className="flex flex-col-reverse sm:flex-row items-stretch sm:items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-xs sm:text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={handleSave}
              className="app-pressable min-h-[44px] sm:min-h-0 px-5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold inline-flex items-center justify-center gap-1.5"
            >
              <Check className="w-4 h-4" />
              <span>Simpan Kelas Khusus</span>
            </button>
          </div>
        </div>
      </div>
    </FormModal>
  );
}
