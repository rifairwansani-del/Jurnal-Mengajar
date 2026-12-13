import React, { useEffect, useMemo, useState } from 'react';
import {
  ArrowRight,
  BookOpen,
  CalendarClock,
  CheckCircle2,
  Copy,
  GraduationCap,
  Layers,
  Loader2,
  UserCheck,
  Users,
} from 'lucide-react';
import {
  PeriodPullOptions,
  PeriodPullResult,
  PortalDatabase,
  SemesterType,
} from '../types';
import {
  collectAllAcademicYears,
  getNextAcademicYearSuggestion,
  summarizeDataByPeriod,
} from '../utils/portalHelpers';
import { FormModal } from './FormModal';

interface PeriodTransferModalProps {
  open: boolean;
  db: PortalDatabase;
  initialTargetPeriod?: { academicYear: string; semester: SemesterType } | null;
  initialSourcePeriod?: { academicYear: string; semester: SemesterType } | null;
  onClose: () => void;
  onPullData: (options: PeriodPullOptions) => Promise<PeriodPullResult>;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
}

export function PeriodTransferModal({
  open,
  db,
  initialTargetPeriod,
  initialSourcePeriod,
  onClose,
  onPullData,
  onToast,
}: PeriodTransferModalProps) {
  const periodSummaries = useMemo(() => summarizeDataByPeriod(db), [db]);
  const allYears = useMemo(() => collectAllAcademicYears(db), [db]);
  const suggestedNextYear = useMemo(() => getNextAcademicYearSuggestion(allYears), [allYears]);

  const targetDefaultYear =
    initialTargetPeriod?.academicYear ||
    db.session.academicYear ||
    db.settings.academicYear ||
    suggestedNextYear;
  const targetDefaultSem: SemesterType =
    initialTargetPeriod?.semester ||
    db.session.semester ||
    db.settings.semester ||
    'Ganjil';

  const [targetAcademicYear, setTargetAcademicYear] = useState(targetDefaultYear);
  const [targetSemester, setTargetSemester] = useState<SemesterType>(targetDefaultSem);
  const [customTargetYearMode, setCustomTargetYearMode] = useState(false);

  const [sourceAcademicYear, setSourceAcademicYear] = useState('');
  const [sourceSemester, setSourceSemester] = useState<SemesterType>('Ganjil');

  const [pullMasterData, setPullMasterData] = useState(true);
  const [pullStudents, setPullStudents] = useState(true);
  const [studentMode, setStudentMode] = useState<'keep' | 'promote'>('keep');
  const [excludeGraduatedOrInactive, setExcludeGraduatedOrInactive] = useState(true);
  const [pullTeachers, setPullTeachers] = useState(true);
  const [pullSchedules, setPullSchedules] = useState(true);
  const [conflictStrategy, setConflictStrategy] = useState<'merge' | 'replace'>('merge');
  const [activateTargetPeriod, setActivateTargetPeriod] = useState(true);
  const [submitting, setSubmitting] = useState(false);

  // Initialize sensible source/target defaults whenever modal opens
  useEffect(() => {
    if (!open) return;
    const tgtY =
      initialTargetPeriod?.academicYear ||
      db.session.academicYear ||
      db.settings.academicYear ||
      suggestedNextYear;
    const tgtS: SemesterType =
      initialTargetPeriod?.semester ||
      db.session.semester ||
      db.settings.semester ||
      'Ganjil';

    setTargetAcademicYear(tgtY);
    setTargetSemester(tgtS);
    setCustomTargetYearMode(!allYears.includes(tgtY));

    let srcY = initialSourcePeriod?.academicYear || '';
    let srcS: SemesterType | undefined = initialSourcePeriod?.semester;

    if (!srcY) {
      const populatedCandidates = periodSummaries.filter(
        (p) =>
          !(p.academicYear === tgtY && p.semester === tgtS) &&
          (p.studentCount > 0 || p.teacherCount > 0 || p.scheduleCount > 0 || p.masterClassCount > 0)
      );
      if (populatedCandidates.length > 0) {
        srcY = populatedCandidates[0].academicYear;
        srcS = populatedCandidates[0].semester;
      } else {
        const fallback = periodSummaries.find(
          (p) => !(p.academicYear === tgtY && p.semester === tgtS)
        );
        srcY = fallback?.academicYear || tgtY;
        srcS = fallback?.semester || (tgtS === 'Genap' ? 'Ganjil' : 'Genap');
      }
    }

    setSourceAcademicYear(srcY);
    setSourceSemester(srcS || 'Ganjil');

    const isCrossYear = srcY.trim() !== tgtY.trim();
    setPullMasterData(true);
    setPullStudents(true);
    setStudentMode(isCrossYear ? 'promote' : 'keep');
    setExcludeGraduatedOrInactive(true);
    setPullTeachers(true);
    setPullSchedules(!isCrossYear);
    setConflictStrategy('merge');
    setActivateTargetPeriod(true);
  }, [open, initialTargetPeriod, initialSourcePeriod, db.session.academicYear, db.session.semester, db.settings.academicYear, db.settings.semester, periodSummaries, allYears, suggestedNextYear]);

  // Auto-suggest studentMode & schedules when source vs target year flips
  useEffect(() => {
    if (!open || !sourceAcademicYear || !targetAcademicYear) return;
    const isCrossYear = sourceAcademicYear.trim() !== targetAcademicYear.trim();
    setStudentMode(isCrossYear ? 'promote' : 'keep');
    setPullSchedules(!isCrossYear);
  }, [open, sourceAcademicYear, targetAcademicYear]);

  const yearSelectOptions = useMemo(() => {
    const set = new Set(allYears);
    if (sourceAcademicYear.trim()) set.add(sourceAcademicYear.trim());
    if (targetAcademicYear.trim()) set.add(targetAcademicYear.trim());
    if (suggestedNextYear) set.add(suggestedNextYear);
    return Array.from(set).filter(Boolean).sort();
  }, [allYears, sourceAcademicYear, targetAcademicYear, suggestedNextYear]);

  const sourceStats = useMemo(
    () =>
      periodSummaries.find(
        (p) => p.academicYear === sourceAcademicYear.trim() && p.semester === sourceSemester
      ),
    [periodSummaries, sourceAcademicYear, sourceSemester]
  );

  const targetStats = useMemo(
    () =>
      periodSummaries.find(
        (p) => p.academicYear === targetAcademicYear.trim() && p.semester === targetSemester
      ),
    [periodSummaries, targetAcademicYear, targetSemester]
  );

  const isSamePeriod =
    sourceAcademicYear.trim() === targetAcademicYear.trim() && sourceSemester === targetSemester;
  const hasAnySelection = pullMasterData || pullStudents || pullTeachers || pullSchedules;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanSourceYear = sourceAcademicYear.trim();
    const cleanTargetYear = targetAcademicYear.trim();

    if (!cleanSourceYear || !cleanTargetYear) {
      onToast('error', 'Tahun ajaran sumber dan tujuan wajib diisi.');
      return;
    }
    if (isSamePeriod) {
      onToast('error', 'Periode sumber dan periode tujuan tidak boleh sama.');
      return;
    }
    if (!hasAnySelection) {
      onToast('info', 'Pilih minimal satu kategori data yang akan ditarik.');
      return;
    }

    setSubmitting(true);
    try {
      const result = await onPullData({
        sourceAcademicYear: cleanSourceYear,
        sourceSemester,
        targetAcademicYear: cleanTargetYear,
        targetSemester,
        pullMasterData,
        pullStudents,
        studentMode,
        excludeGraduatedOrInactive,
        pullTeachers,
        pullSchedules,
        conflictStrategy,
        activateTargetPeriod,
      });

      const parts: string[] = [];
      if (result.masterClassesCopied > 0 || result.masterSubjectsCopied > 0) {
        parts.push(
          `${result.masterClassesCopied} kelas & ${result.masterSubjectsCopied} mapel master`
        );
      }
      if (result.studentsCopied > 0) {
        const extra =
          result.studentsPromoted > 0 ? ` (${result.studentsPromoted} naik kelas)` : '';
        parts.push(`${result.studentsCopied} siswa${extra}`);
      }
      if (result.teachersCopied > 0) {
        parts.push(`${result.teachersCopied} guru`);
      }
      if (result.schedulesCopied > 0) {
        parts.push(`${result.schedulesCopied} jadwal`);
      }

      const summaryText =
        parts.length > 0
          ? `Berhasil menarik ${parts.join(', ')} ke TA ${cleanTargetYear} (${targetSemester}).`
          : `Penarikan selesai tanpa item baru (seluruh data sudah ada atau periode sumber kosong).`;
      onToast(parts.length > 0 ? 'success' : 'info', summaryText);
      onClose();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menarik data antar periode.';
      onToast('error', msg);
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <FormModal
      open={open}
      title="Tarik Data dari Periode Sebelumnya"
      subtitle="Salin master data, siswa (tetap atau naik kelas), guru, dan jadwal ke semester/tahun ajaran tujuan tanpa mengubah arsip lama"
      maxWidthClass="max-w-3xl"
      onClose={() => {
        if (!submitting) onClose();
      }}
    >
      <form onSubmit={handleSubmit} className="p-5 space-y-5">
        {/* Source & Target Period Selector */}
        <div className="grid grid-cols-1 md:grid-cols-11 gap-3 items-stretch">
          <div className="md:col-span-5 rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-2.5">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold uppercase tracking-wide text-slate-600">
                1. Dari Periode Sumber
              </span>
            </div>
            <div className="grid grid-cols-2 gap-2">
              <select
                value={sourceAcademicYear}
                onChange={(e) => setSourceAcademicYear(e.target.value)}
                aria-label="Tahun Ajaran Sumber"
                className="px-2.5 py-2 text-xs font-semibold border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                {yearSelectOptions.map((yr) => (
                  <option key={`src-${yr}`} value={yr}>
                    {yr}
                  </option>
                ))}
              </select>
              <select
                value={sourceSemester}
                onChange={(e) => setSourceSemester(e.target.value as SemesterType)}
                aria-label="Semester Sumber"
                className="px-2.5 py-2 text-xs font-semibold border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="Ganjil">Ganjil</option>
                <option value="Genap">Genap</option>
              </select>
            </div>
            <p className="text-[11px] text-slate-600 font-mono-tabular">
              Tersedia: {sourceStats?.studentCount ?? 0} Siswa · {sourceStats?.teacherCount ?? 0}{' '}
              Guru · {sourceStats?.scheduleCount ?? 0} Jadwal ·{' '}
              {sourceStats?.masterClassCount ?? 0} Kelas Master
            </p>
          </div>

          <div className="md:col-span-1 flex items-center justify-center py-1">
            <div className="w-8 h-8 rounded-full bg-indigo-50 border border-indigo-200 flex items-center justify-center text-indigo-600">
              <ArrowRight className="w-4 h-4 rotate-90 md:rotate-0" />
            </div>
          </div>

          <div className="md:col-span-5 rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5 space-y-2.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-bold uppercase tracking-wide text-indigo-900">
                2. Ke Periode Tujuan
              </span>
              <button
                type="button"
                onClick={() => setCustomTargetYearMode((v) => !v)}
                className="text-[11px] font-semibold text-indigo-600 hover:underline"
              >
                {customTargetYearMode ? 'Pilih dari daftar' : 'Ketik TA baru'}
              </button>
            </div>
            <div className="grid grid-cols-2 gap-2">
              {customTargetYearMode ? (
                <input
                  type="text"
                  value={targetAcademicYear}
                  onChange={(e) => setTargetAcademicYear(e.target.value)}
                  placeholder="Contoh: 2026/2027"
                  aria-label="Tahun Ajaran Tujuan"
                  className="px-2.5 py-2 text-xs font-semibold border border-indigo-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              ) : (
                <select
                  value={targetAcademicYear}
                  onChange={(e) => setTargetAcademicYear(e.target.value)}
                  aria-label="Tahun Ajaran Tujuan"
                  className="px-2.5 py-2 text-xs font-semibold border border-indigo-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  {yearSelectOptions.map((yr) => (
                    <option key={`tgt-${yr}`} value={yr}>
                      {yr}
                    </option>
                  ))}
                </select>
              )}
              <select
                value={targetSemester}
                onChange={(e) => setTargetSemester(e.target.value as SemesterType)}
                aria-label="Semester Tujuan"
                className="px-2.5 py-2 text-xs font-semibold border border-indigo-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="Ganjil">Ganjil</option>
                <option value="Genap">Genap</option>
              </select>
            </div>
            <p className="text-[11px] text-indigo-900/80 font-mono-tabular">
              Saat ini: {targetStats?.studentCount ?? 0} Siswa · {targetStats?.teacherCount ?? 0}{' '}
              Guru · {targetStats?.scheduleCount ?? 0} Jadwal ·{' '}
              {targetStats?.masterClassCount ?? 0} Kelas Master
            </p>
          </div>
        </div>

        {isSamePeriod && (
          <div className="rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs text-rose-700 font-medium">
            Periode sumber dan periode tujuan sama. Pilih semester atau tahun ajaran tujuan yang berbeda.
          </div>
        )}

        {/* Categories to Pull */}
        <div className="space-y-3">
          <p className="text-xs font-bold uppercase tracking-wide text-slate-600">
            3. Pilih Data yang Ingin Ditarik
          </p>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {/* Master Data */}
            <label
              className={`rounded-xl border p-3.5 cursor-pointer transition-colors flex items-start gap-3 ${
                pullMasterData
                  ? 'border-indigo-300 bg-indigo-50/40'
                  : 'border-slate-200 hover:bg-slate-50'
              }`}
            >
              <input
                type="checkbox"
                checked={pullMasterData}
                onChange={(e) => setPullMasterData(e.target.checked)}
                className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
              />
              <div className="min-w-0">
                <div className="flex items-center gap-1.5 text-xs font-bold text-slate-900">
                  <Layers className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  <span>Master Data &amp; Kelas Khusus</span>
                </div>
                <p className="text-[11px] text-slate-500 mt-1">
                  Salin daftar Kelas, Mata Pelajaran, Jenis Ujian, dan pemetaan anggota Kelas Khusus (TKA/OSN).
                </p>
              </div>
            </label>

            {/* Guru */}
            <label
              className={`rounded-xl border p-3.5 cursor-pointer transition-colors flex items-start gap-3 ${
                pullTeachers
                  ? 'border-indigo-300 bg-indigo-50/40'
                  : 'border-slate-200 hover:bg-slate-50'
              }`}
            >
              <input
                type="checkbox"
                checked={pullTeachers}
                onChange={(e) => setPullTeachers(e.target.checked)}
                className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
              />
              <div className="min-w-0">
                <div className="flex items-center gap-1.5 text-xs font-bold text-slate-900">
                  <UserCheck className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  <span>Data Guru &amp; Penugasan Mapel/Kelas</span>
                </div>
                <p className="text-[11px] text-slate-500 mt-1">
                  Salin daftar guru beserta mata pelajaran diampu dan kelas per mapel ke periode tujuan.
                </p>
              </div>
            </label>

            {/* Siswa */}
            <div
              className={`md:col-span-2 rounded-xl border p-3.5 transition-colors space-y-3 ${
                pullStudents ? 'border-indigo-300 bg-indigo-50/30' : 'border-slate-200'
              }`}
            >
              <label className="flex items-start gap-3 cursor-pointer">
                <input
                  type="checkbox"
                  checked={pullStudents}
                  onChange={(e) => setPullStudents(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                />
                <div className="min-w-0">
                  <div className="flex items-center gap-1.5 text-xs font-bold text-slate-900">
                    <Users className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                    <span>Data Induk Siswa</span>
                  </div>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Pilih apakah siswa mempertahankan rombel yang sama (transisi Ganjil ke Genap) atau otomatis naik tingkat (Tahun Ajaran baru).
                  </p>
                </div>
              </label>

              {pullStudents && (
                <div className="pl-6 space-y-2.5 border-t border-indigo-100 pt-2.5">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <label
                      className={`rounded-lg border px-3 py-2 cursor-pointer flex items-start gap-2 text-xs ${
                        studentMode === 'keep'
                          ? 'border-indigo-500 bg-white text-indigo-950 shadow-2xs'
                          : 'border-slate-200 bg-white/70 text-slate-700'
                      }`}
                    >
                      <input
                        type="radio"
                        name="student-pull-mode"
                        checked={studentMode === 'keep'}
                        onChange={() => setStudentMode('keep')}
                        className="mt-0.5 text-indigo-600"
                      />
                      <div>
                        <span className="font-bold block">Pertahankan Kelas Sama</span>
                        <span className="text-[11px] text-slate-500">
                          Untuk transisi Semester Ganjil → Genap di TA yang sama.
                        </span>
                      </div>
                    </label>

                    <label
                      className={`rounded-lg border px-3 py-2 cursor-pointer flex items-start gap-2 text-xs ${
                        studentMode === 'promote'
                          ? 'border-indigo-500 bg-white text-indigo-950 shadow-2xs'
                          : 'border-slate-200 bg-white/70 text-slate-700'
                      }`}
                    >
                      <input
                        type="radio"
                        name="student-pull-mode"
                        checked={studentMode === 'promote'}
                        onChange={() => setStudentMode('promote')}
                        className="mt-0.5 text-indigo-600"
                      />
                      <div>
                        <span className="font-bold inline-flex items-center gap-1">
                          <GraduationCap className="w-3.5 h-3.5 text-indigo-600" />
                          Naik Kelas Otomatis
                        </span>
                        <span className="text-[11px] text-slate-500 block">
                          X→XI→XII, 7→8→9; kelas akhir ditandai Lulus.
                        </span>
                      </div>
                    </label>
                  </div>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={excludeGraduatedOrInactive}
                      onChange={(e) => setExcludeGraduatedOrInactive(e.target.checked)}
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    />
                    <span>
                      Kecualikan siswa berstatus Lulus / Pindah / Nonaktif (termasuk tingkat akhir saat naik kelas)
                    </span>
                  </label>
                </div>
              )}
            </div>

            {/* Jadwal Mengajar */}
            <label
              className={`md:col-span-2 rounded-xl border p-3.5 cursor-pointer transition-colors flex items-start gap-3 ${
                pullSchedules
                  ? 'border-indigo-300 bg-indigo-50/40'
                  : 'border-slate-200 hover:bg-slate-50'
              }`}
            >
              <input
                type="checkbox"
                checked={pullSchedules}
                onChange={(e) => setPullSchedules(e.target.checked)}
                className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
              />
              <div className="min-w-0">
                <div className="flex items-center gap-1.5 text-xs font-bold text-slate-900">
                  <CalendarClock className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  <span>Jadwal Mengajar</span>
                </div>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  Salin seluruh jadwal jam mengajar ke periode tujuan. (Jurnal dan nilai tidak ikut disalin agar periode baru mulai bersih.)
                </p>
              </div>
            </label>
          </div>
        </div>

        {/* Conflict Strategy & Activation */}
        <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-3.5 space-y-3">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <span className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
              <BookOpen className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
              Jika Periode Tujuan Sudah Memiliki Data
            </span>
            <div className="flex flex-wrap items-center gap-3 text-xs">
              <label className="inline-flex items-center gap-1.5 min-h-[36px] cursor-pointer font-medium text-slate-700">
                <input
                  type="radio"
                  name="pull-conflict"
                  checked={conflictStrategy === 'merge'}
                  onChange={() => setConflictStrategy('merge')}
                  className="text-indigo-600"
                />
                Gabung &amp; Lewati Duplikat
              </label>
              <label className="inline-flex items-center gap-1.5 min-h-[36px] cursor-pointer font-medium text-rose-700">
                <input
                  type="radio"
                  name="pull-conflict"
                  checked={conflictStrategy === 'replace'}
                  onChange={() => setConflictStrategy('replace')}
                  className="text-rose-600"
                />
                Timpa Kategori Terpilih
              </label>
            </div>
          </div>

          <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-800 cursor-pointer pt-2 border-t border-slate-200/80 w-full">
            <input
              type="checkbox"
              checked={activateTargetPeriod}
              onChange={(e) => setActivateTargetPeriod(e.target.checked)}
              className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
            />
            <span>
              Langsung aktifkan TA {targetAcademicYear || '...'} ({targetSemester}) setelah penarikan selesai
            </span>
          </label>
        </div>

        {/* Footer */}
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pt-2 border-t border-slate-200">
          <p className="text-[11px] text-slate-500">
            Arsip Jurnal &amp; Nilai pada periode sumber tidak berubah.
          </p>
          <div className="flex flex-col-reverse sm:flex-row items-stretch sm:items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={submitting}
              onClick={onClose}
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-50"
            >
              Batal
            </button>
            <button
              type="submit"
              disabled={submitting || isSamePeriod || !hasAnySelection}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-300 disabled:cursor-not-allowed text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5"
            >
              {submitting ? (
                <>
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  <span>Menyalin Data...</span>
                </>
              ) : (
                <>
                  {conflictStrategy === 'replace' ? (
                    <CheckCircle2 className="w-3.5 h-3.5" />
                  ) : (
                    <Copy className="w-3.5 h-3.5" />
                  )}
                  <span>Tarik Data Sekarang</span>
                </>
              )}
            </button>
          </div>
        </div>
      </form>
    </FormModal>
  );
}
