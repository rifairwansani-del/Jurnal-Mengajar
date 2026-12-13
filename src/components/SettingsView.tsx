import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  Building2,
  CalendarDays,
  CalendarRange,
  Check,
  Clock,
  Database,
  Download,
  FileSpreadsheet,
  FileText,
  Globe,
  GripVertical,
  History,
  ImagePlus,
  Italic,
  Layers,
  Lock,
  Palette,
  Pencil,
  PenLine,
  Plus,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  ShieldCheck,
  Stamp,
  Trash2,
  Type,
  Underline,
  Upload,
  X,
} from 'lucide-react';
import {
  AcademicCalendarCategory,
  AcademicCalendarEvent,
  AuditLogAction,
  AuditLogEntity,
  EffectiveDayMode,
  KopLineKey,
  KopLineStyle,
  KopTextAlign,
  LessonBreakSlot,
  LessonPeriodSlot,
  PeriodPullOptions,
  PeriodPullResult,
  PortalDatabase,
  PrintFontFamily,
  SemesterType,
  Student,
  SystemSettings,
  Teacher,
  ThemeId,
} from '../types';
import { exportRowsToXlsx } from '../utils/exportHelpers';
import {
  ACADEMIC_EVENT_CATEGORY_META,
  calculateEffectiveSchoolDays,
  collectAllAcademicYears,
  compareStudentsByClassAndAbsent,
  compressImageFileToDataUrl,
  DEFAULT_KOP_LINE_SPACING,
  DEFAULT_KOP_LINE_STYLES,
  DEFAULT_LESSON_BREAK_SLOTS,
  DEFAULT_LESSON_PERIOD_SLOTS,
  formatShortDateId,
  getDefaultSemesterDateRange,
  getNextAcademicYearSuggestion,
  getPeriodScopedDatabase,
  getPresetCalendarEventsForPeriod,
  getPrintFontCss,
  getStudentsForClass,
  getTeachersAssignedToClass,
  getTeachersAssignedToSubject,
  getTodayISO,
  isPlannedJournal,
  isSpecialClass,
  KOP_LINE_KEYS,
  normalizeKopLineSpacing,
  normalizeKopSurat,
  normalizeLessonBreakSlots,
  normalizeLessonPeriodSlots,
  removeClassFromTeacher,
  renameClassInTeacher,
  renameSubjectInTeacher,
  resolveKopLineStyle,
  summarizeDataByPeriod,
} from '../utils/portalHelpers';
import { PORTAL_THEMES } from '../utils/themeConfig';
import { ConfirmDialogState } from './FeedbackUI';
import { PeriodTransferModal } from './PeriodTransferModal';
import { SignaturePadModal } from './SignaturePadModal';
import { SpecialClassModal } from './SpecialClassModal';
import { StudentDetailModal } from './StudentDetailModal';
import { isSessionAdmin } from '../utils/rolePermissions';

interface SettingsViewProps {
  db: PortalDatabase;
  onUpdateSettings: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onBatchUpdateTeachers?: (teachers: Teacher[]) => void;
  onUpsertAcademicEvent?: (event: AcademicCalendarEvent) => void;
  onImportAcademicEventsBatch?: (
    events: Omit<AcademicCalendarEvent, 'id' | 'updatedAt'>[]
  ) => number;
  onDeleteAcademicEvent?: (id: string) => void;
  onChangePeriod?: (academicYear: string, semester: SemesterType) => void;
  onPullDataBetweenPeriods?: (options: PeriodPullOptions) => Promise<PeriodPullResult>;
  onClearPeriodData?: (
    academicYear: string,
    semester: SemesterType
  ) => Promise<{ deletedCount: number }>;
  onRestoreDatabase: (incoming: PortalDatabase) => void;
  onResetAllData: () => void;
  syncing?: boolean;
  lastSyncedAt?: string | null;
  onSyncNow?: () => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

type MasterKey =
  | 'masterClasses'
  | 'masterSubjects'
  | 'masterExamTypes'
  | 'masterAcademicYears';

const HEADER_STOPWORDS = new Set([
  'no',
  'nomor',
  'item',
  'nama',
  'kelas',
  'nama kelas',
  'daftar kelas',
  'mapel',
  'mata pelajaran',
  'nama mapel',
  'jenis ujian',
  'ujian',
  'tahun ajaran',
  'periode',
]);

function MasterListCard({
  title,
  subtitle,
  columnLabel,
  samplePlaceholder,
  sampleRows,
  exportFilePrefix,
  items,
  activeHighlightItem,
  onAdd,
  onBatchAdd,
  onRename,
  onDelete,
  onBatchDelete,
  onReorder,
  onInspectItem,
  showAllByDefault = false,
  onToast,
  onConfirm,
}: {
  title: string;
  subtitle: string;
  columnLabel: string;
  samplePlaceholder: string;
  sampleRows: string[];
  exportFilePrefix: string;
  items: string[];
  activeHighlightItem?: string;
  onAdd: (value: string) => void;
  onBatchAdd: (values: string[], sourceLabel?: string) => number;
  onRename: (index: number, nextValue: string) => void;
  onDelete: (index: number) => void;
  onBatchDelete: (indices: number[]) => void;
  onReorder?: (nextItems: string[]) => void;
  onInspectItem?: (item: string) => void;
  showAllByDefault?: boolean;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}) {
  const [newValue, setNewValue] = useState('');
  const [editIdx, setEditIdx] = useState<number | null>(null);
  const [editVal, setEditVal] = useState('');
  const [importOpen, setImportOpen] = useState(false);
  const [importText, setImportText] = useState('');
  const [selectMode, setSelectMode] = useState(false);
  const [selectedIndices, setSelectedIndices] = useState<Set<number>>(new Set());
  const [showAllItems, setShowAllItems] = useState(showAllByDefault);
  const [draggedIdx, setDraggedIdx] = useState<number | null>(null);
  const [dragOverIdx, setDragOverIdx] = useState<number | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const canDragReorder = Boolean(onReorder) && !selectMode && editIdx === null && items.length > 1;

  const handleDropReorder = (targetIdx: number) => {
    if (!onReorder || draggedIdx === null || draggedIdx === targetIdx) {
      setDraggedIdx(null);
      setDragOverIdx(null);
      return;
    }
    const nextItems = [...items];
    const [moved] = nextItems.splice(draggedIdx, 1);
    if (moved !== undefined) {
      nextItems.splice(targetIdx, 0, moved);
      onReorder(nextItems);
    }
    setDraggedIdx(null);
    setDragOverIdx(null);
  };

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newValue.trim();
    if (!trimmed) {
      onToast('info', `Masukkan ${columnLabel.toLowerCase()} terlebih dahulu.`);
      return;
    }
    onAdd(trimmed);
    setNewValue('');
  };

  const commitEdit = (idx: number) => {
    const trimmed = editVal.trim();
    if (trimmed) {
      onRename(idx, trimmed);
    }
    setEditIdx(null);
  };

  const handleDownloadTemplate = () => {
    exportRowsToXlsx(
      columnLabel,
      [columnLabel],
      sampleRows.map((val) => [val]),
      `Template_${exportFilePrefix}_E-Guru.xlsx`
    );
    onToast('success', `Template Excel ${title} berhasil diunduh.`);
  };

  const handleExportItems = () => {
    if (items.length === 0) {
      onToast('info', `Belum ada item pada ${title} untuk diekspor.`);
      return;
    }
    exportRowsToXlsx(
      columnLabel,
      ['No', columnLabel],
      items.map((item, idx) => [idx + 1, item]),
      `Ekspor_${exportFilePrefix}_${getTodayISO()}.xlsx`
    );
    onToast('success', `${items.length} item ${title} berhasil diekspor ke Excel.`);
  };

  const handlePasteImport = () => {
    const lines = importText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter((l) => l.length > 0);
    if (lines.length === 0) {
      onToast('info', 'Masukkan minimal 1 baris item untuk diimpor.');
      return;
    }
    onConfirm({
      title: `Simpan Data Impor ${title}?`,
      description: `Ditemukan ${lines.length} baris untuk ${title}. Apakah Anda ingin menyimpan data impor ini sekarang?`,
      confirmLabel: 'Ya, Simpan Data',
      onConfirm: () => {
        const addedCount = onBatchAdd(lines);
        if (addedCount > 0) {
          setImportText('');
          setImportOpen(false);
        }
      },
      onCancel: () => {
        onToast('info', `Impor ${title} dibatalkan, data belum disimpan.`);
      },
    });
  };

  const handleExcelFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const ext = file.name.split('.').pop()?.toLowerCase() || '';
      let parsedValues: string[] = [];

      if (ext === 'csv' || ext === 'txt') {
        const text = await file.text();
        parsedValues = text
          .split(/\r?\n/)
          .map((line) => {
            const cells = line.split(/[;,\t]/).map((c) => c.trim()).filter(Boolean);
            if (cells.length === 0) return '';
            if (cells.length >= 2 && /^\d+$/.test(cells[0])) return cells[1];
            return cells[0];
          })
          .filter(Boolean);
      } else {
        const buffer = await file.arrayBuffer();
        const wb = XLSX.read(buffer, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json<(string | number | undefined)[]>(sheet, {
          header: 1,
          defval: '',
        });
        parsedValues = rows
          .map((row) => {
            const cleanCells = row
              .map((cell) => String(cell ?? '').trim())
              .filter(Boolean);
            if (cleanCells.length === 0) return '';
            if (cleanCells.length >= 2 && /^\d+$/.test(cleanCells[0])) {
              return cleanCells[1];
            }
            return cleanCells[0];
          })
          .filter(Boolean);
      }

      if (parsedValues.length > 0 && HEADER_STOPWORDS.has(parsedValues[0].toLowerCase())) {
        parsedValues = parsedValues.slice(1);
      }

      if (parsedValues.length === 0) {
        onToast('error', 'File tidak berisi data item yang valid.');
        return;
      }

      onConfirm({
        title: `Simpan Data Impor ${title}?`,
        description: `File "${file.name}" berisi ${parsedValues.length} item untuk ${title}. Apakah Anda ingin menyimpan data impor ini?`,
        confirmLabel: 'Ya, Simpan Data',
        onConfirm: () => {
          const addedCount = onBatchAdd(parsedValues, `File "${file.name}"`);
          if (addedCount > 0) {
            setImportText('');
            setImportOpen(false);
          }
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

  const toggleSelectMode = (checked: boolean) => {
    setSelectMode(checked);
    if (!checked) {
      setSelectedIndices(new Set());
    }
  };

  const toggleItemIndex = (idx: number) => {
    setSelectedIndices((prev) => {
      const next = new Set(prev);
      if (next.has(idx)) next.delete(idx);
      else next.add(idx);
      return next;
    });
  };

  const toggleSelectAllItems = () => {
    if (items.length > 0 && selectedIndices.size === items.length) {
      setSelectedIndices(new Set());
    } else {
      setSelectedIndices(new Set(items.map((_, i) => i)));
    }
  };

  const handleDeleteSelected = () => {
    if (selectedIndices.size === 0) return;
    onBatchDelete(Array.from(selectedIndices));
    setSelectedIndices(new Set());
    setSelectMode(false);
  };

  return (
    <div className="bg-white border border-slate-200 rounded-2xl p-4 shadow-xs flex flex-col gap-3">
      {/* Header Row */}
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0">
          <h3 className="text-[15px] font-bold text-slate-900 leading-snug">{title}</h3>
          <p className="text-[11px] text-slate-500 mt-0.5 leading-snug">{subtitle}</p>
        </div>
        <label className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 cursor-pointer shrink-0 select-none pt-0.5">
          <input
            type="checkbox"
            checked={selectMode}
            onChange={(e) => toggleSelectMode(e.target.checked)}
            className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
          />
          <span>Pilih</span>
        </label>
      </div>

      {/* Action Buttons Row: Template | Impor/Tutup | Ekspor */}
      <div className="flex items-center gap-1.5 flex-wrap">
        <button
          type="button"
          onClick={handleDownloadTemplate}
          className="px-2.5 py-1.5 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-[11px] font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shadow-2xs"
        >
          <Download className="w-3.5 h-3.5 text-indigo-500" />
          <span>Template</span>
        </button>

        <button
          type="button"
          onClick={() => setImportOpen((v) => !v)}
          className="px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-[11px] font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shadow-2xs"
        >
          <Upload className="w-3.5 h-3.5" />
          <span>{importOpen ? 'Tutup' : 'Impor'}</span>
        </button>

        <button
          type="button"
          onClick={handleExportItems}
          className="px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shadow-2xs"
        >
          <FileSpreadsheet className="w-3.5 h-3.5" />
          <span>Ekspor</span>
        </button>
      </div>

      {/* Expandable Inline Bulk Import Panel */}
      {importOpen && (
        <div className="rounded-2xl border border-indigo-200 bg-indigo-50/25 p-3 space-y-2.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[11px] font-bold text-slate-800">1 baris = 1 item</span>
            <label className="cursor-pointer px-2.5 py-1 rounded-full border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-600 text-[11px] font-semibold inline-flex items-center gap-1 shadow-2xs transition-colors whitespace-nowrap">
              <Upload className="w-3 h-3" />
              <span>File Excel</span>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv,.txt"
                onChange={handleExcelFileUpload}
                className="hidden"
              />
            </label>
          </div>

          <textarea
            rows={3}
            value={importText}
            onChange={(e) => setImportText(e.target.value)}
            placeholder={samplePlaceholder}
            className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-indigo-500 resize-y"
          />

          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => {
                setImportText('');
                setImportOpen(false);
              }}
              className="px-3 py-1.5 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-semibold transition-colors"
            >
              Batal
            </button>
            <button
              type="button"
              onClick={handlePasteImport}
              disabled={!importText.trim()}
              className="px-3.5 py-1.5 rounded-full bg-indigo-600 hover:bg-indigo-700 disabled:bg-indigo-300 disabled:cursor-not-allowed text-white text-[11px] font-semibold transition-colors"
            >
              Impor
            </button>
          </div>
        </div>
      )}

      {/* Quick Single-Item Add Bar */}
      <form onSubmit={handleAdd} className="flex flex-col min-[400px]:flex-row items-stretch min-[400px]:items-center gap-2">
        <input
          type="text"
          value={newValue}
          onChange={(e) => setNewValue(e.target.value)}
          placeholder={`Contoh: ${samplePlaceholder}`}
          className="flex-1 min-w-0 px-3.5 py-2 text-xs border border-slate-200 rounded-full bg-white focus:outline-none focus:border-indigo-600 placeholder:text-slate-400"
        />
        <button
          type="submit"
          className="min-h-[44px] sm:min-h-0 justify-center app-pressable px-3.5 py-2 rounded-full bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold transition-colors inline-flex items-center gap-1 whitespace-nowrap shrink-0 shadow-xs"
        >
          <Plus className="w-3.5 h-3.5" />
          <span>Tambah</span>
        </button>
      </form>

      {/* Bulk Select Controls Bar */}
      {selectMode && items.length > 0 && (
        <div className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 text-[11px]">
          <button
            type="button"
            onClick={toggleSelectAllItems}
            className="font-semibold text-indigo-600 hover:underline"
          >
            {selectedIndices.size === items.length ? 'Batal Semua' : `Pilih Semua (${items.length})`}
          </button>
          <button
            type="button"
            onClick={handleDeleteSelected}
            disabled={selectedIndices.size === 0}
            className="px-2.5 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:bg-rose-300 text-white font-semibold inline-flex items-center gap-1 transition-colors"
          >
            <Trash2 className="w-3 h-3" />
            <span>Hapus ({selectedIndices.size})</span>
          </button>
        </div>
      )}

      {/* Items List (Supports Show-All & Drag-Drop Position Reordering) */}
      {items.length > 6 && (
        <div className="flex items-center justify-between text-[11px] text-slate-500 px-1">
          <span>
            {items.length} item{canDragReorder ? ' · seret untuk atur posisi' : ''}
          </span>
          <button
            type="button"
            onClick={() => setShowAllItems((v) => !v)}
            className="font-semibold text-indigo-600 hover:underline"
          >
            {showAllItems ? 'Batasi Tinggi' : `Tampilkan Semua (${items.length})`}
          </button>
        </div>
      )}

      <div
        className={`divide-y divide-slate-100 border-t border-slate-100 ${
          showAllItems ? '' : 'max-h-56 overflow-y-auto table-scroll'
        }`}
      >
        {items.length === 0 ? (
          <p className="px-3 py-5 text-xs text-slate-400 text-center">Belum ada item.</p>
        ) : (
          items.map((item, idx) => {
            const isDragging = draggedIdx === idx;
            const isDragTarget = dragOverIdx === idx && draggedIdx !== null && draggedIdx !== idx;
            return (
              <div
                key={`${item}-${idx}`}
                draggable={canDragReorder}
                onDragStart={(e) => {
                  if (!canDragReorder) return;
                  setDraggedIdx(idx);
                  setDragOverIdx(idx);
                  e.dataTransfer.effectAllowed = 'move';
                  e.dataTransfer.setData('text/plain', String(idx));
                }}
                onDragOver={(e) => {
                  if (!canDragReorder || draggedIdx === null) return;
                  e.preventDefault();
                  e.dataTransfer.dropEffect = 'move';
                  if (dragOverIdx !== idx) setDragOverIdx(idx);
                }}
                onDrop={(e) => {
                  if (!canDragReorder) return;
                  e.preventDefault();
                  handleDropReorder(idx);
                }}
                onDragEnd={() => {
                  setDraggedIdx(null);
                  setDragOverIdx(null);
                }}
                className={`px-2 py-2 flex items-center justify-between gap-2 rounded-lg transition-colors ${
                  isDragging
                    ? 'opacity-50 bg-indigo-50/70'
                    : isDragTarget
                    ? 'bg-indigo-50/80 ring-2 ring-indigo-400'
                    : 'hover:bg-slate-50'
                }`}
              >
                {editIdx === idx ? (
                  <div className="flex-1 flex items-center gap-1.5">
                    <input
                      type="text"
                      value={editVal}
                      onChange={(e) => setEditVal(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          commitEdit(idx);
                        } else if (e.key === 'Escape') {
                          setEditIdx(null);
                        }
                      }}
                      autoFocus
                      className="flex-1 min-w-0 px-2.5 py-1 text-xs border border-indigo-400 rounded-lg focus:outline-none"
                    />
                    <button
                      type="button"
                      onClick={() => commitEdit(idx)}
                      className="min-w-[40px] min-h-[40px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1 flex items-center justify-center rounded text-emerald-700 hover:bg-emerald-50 app-pressable"
                      aria-label="Simpan"
                    >
                      <Check className="w-4 h-4 sm:w-3.5 sm:h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => setEditIdx(null)}
                      className="min-w-[40px] min-h-[40px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1 flex items-center justify-center rounded text-slate-500 hover:bg-slate-100 app-pressable"
                      aria-label="Batal"
                    >
                      <X className="w-4 h-4 sm:w-3.5 sm:h-3.5" />
                    </button>
                  </div>
                ) : (
                  <>
                    <div className="flex items-center gap-1.5 min-w-0 flex-1">
                      {canDragReorder && (
                        <span
                          className="text-slate-400 hover:text-indigo-600 cursor-grab active:cursor-grabbing shrink-0"
                          title="Seret untuk mengubah urutan posisi"
                        >
                          <GripVertical className="w-3.5 h-3.5" />
                        </span>
                      )}
                      {selectMode && (
                        <input
                          type="checkbox"
                          checked={selectedIndices.has(idx)}
                          onChange={() => toggleItemIndex(idx)}
                          className="w-4 h-4 sm:w-3.5 sm:h-3.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 shrink-0"
                          aria-label={`Pilih ${item}`}
                        />
                      )}
                      {onInspectItem ? (
                        <button
                          type="button"
                          onClick={() => onInspectItem(item)}
                          title={`Klik untuk membuka detail ${item}`}
                          className="text-left text-xs sm:text-sm font-medium text-slate-800 hover:text-indigo-600 hover:underline truncate py-1"
                        >
                          {item}
                        </button>
                      ) : (
                        <span className="text-xs sm:text-sm text-slate-800 truncate">
                          {item}
                          {activeHighlightItem === item && (
                            <span className="text-[11px] font-semibold text-indigo-600 ml-1.5">
                              · Aktif
                            </span>
                          )}
                        </span>
                      )}
                    </div>
                    <div className="flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => {
                          setEditIdx(idx);
                          setEditVal(item);
                        }}
                        className="min-w-[40px] min-h-[40px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 flex items-center justify-center rounded text-slate-500 hover:text-slate-800 hover:bg-slate-100 app-pressable"
                        aria-label={`Edit ${item}`}
                      >
                        <Pencil className="w-4 h-4 sm:w-3.5 sm:h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => onDelete(idx)}
                        className="min-w-[40px] min-h-[40px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 flex items-center justify-center rounded text-rose-600 hover:bg-rose-50 app-pressable"
                        aria-label={`Hapus ${item}`}
                      >
                        <Trash2 className="w-4 h-4 sm:w-3.5 sm:h-3.5" />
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
  );
}

export function SettingsView({
  db,
  onUpdateSettings,
  onBatchUpdateTeachers,
  onUpsertAcademicEvent,
  onImportAcademicEventsBatch,
  onDeleteAcademicEvent,
  onChangePeriod,
  onPullDataBetweenPeriods,
  onClearPeriodData,
  onRestoreDatabase,
  onResetAllData,
  syncing = false,
  lastSyncedAt,
  onSyncNow,
  onToast,
  onConfirm,
}: SettingsViewProps) {
  const scopedDb = useMemo(() => getPeriodScopedDatabase(db), [db]);
  const { settings } = scopedDb;
  const restoreInputRef = useRef<HTMLInputElement | null>(null);

  // Local editable state for Period & Officials
  const [academicYear, setAcademicYear] = useState(settings.academicYear);
  const [semester, setSemester] = useState<SemesterType | ''>(settings.semester);
  const [quickNewYear, setQuickNewYear] = useState('');
  const [quickNewSemester, setQuickNewSemester] = useState<SemesterType>('Ganjil');
  const [transferModalState, setTransferModalState] = useState<{
    open: boolean;
    targetPeriod?: { academicYear: string; semester: SemesterType } | null;
  }>({ open: false, targetPeriod: null });
  const [signatureLocation, setSignatureLocation] = useState(settings.signatureLocation);
  const [principalTitle, setPrincipalTitle] = useState(settings.principalTitle);
  const [principalName, setPrincipalName] = useState(settings.principalName);
  const [principalNip, setPrincipalNip] = useState(settings.principalNip);
  const [principalSignatureImage, setPrincipalSignatureImage] = useState(
    settings.principalSignatureImage
  );
  const [defaultSchoolStampImage, setDefaultSchoolStampImage] = useState(
    settings.defaultSchoolStampImage
  );
  const [sigModalOpen, setSigModalOpen] = useState(false);

  // Identity & Theme
  const [themeId, setThemeId] = useState<ThemeId>(settings.themeId);
  const [identity, setIdentity] = useState(settings.identity);

  // Kop Surat state
  const [kop, setKop] = useState(settings.kopSurat);

  // Teacher Profile & Account
  const [teacherName, setTeacherName] = useState(settings.teacherName);
  const [teacherNip, setTeacherNip] = useState(settings.teacherNip);
  const [schoolName, setSchoolName] = useState(settings.schoolName);
  const [email, setEmail] = useState(settings.email);

  // School Lesson Timetable (Master Jam Pelajaran & Istirahat)
  const [periodSlots, setPeriodSlots] = useState<LessonPeriodSlot[]>(() =>
    normalizeLessonPeriodSlots(settings.lessonPeriodSlots)
  );
  const [breakSlots, setBreakSlots] = useState<LessonBreakSlot[]>(() =>
    normalizeLessonBreakSlots(settings.lessonBreakSlots)
  );
  const [quickFirstStart, setQuickFirstStart] = useState('07:00');
  const [quickJpMinutes, setQuickJpMinutes] = useState<number>(45);

  const prevSettingsRef = useRef(settings);

  useEffect(() => {
    const prev = prevSettingsRef.current;
    if (prev === settings) return;

    if (academicYear === prev.academicYear) setAcademicYear(settings.academicYear);
    if (semester === prev.semester) setSemester(settings.semester);
    if (signatureLocation === prev.signatureLocation) {
      setSignatureLocation(settings.signatureLocation);
    }
    if (principalTitle === prev.principalTitle) setPrincipalTitle(settings.principalTitle);
    if (principalName === prev.principalName) setPrincipalName(settings.principalName);
    if (principalNip === prev.principalNip) setPrincipalNip(settings.principalNip);
    if (principalSignatureImage === prev.principalSignatureImage) {
      setPrincipalSignatureImage(settings.principalSignatureImage);
    }
    if (defaultSchoolStampImage === prev.defaultSchoolStampImage) {
      setDefaultSchoolStampImage(settings.defaultSchoolStampImage);
    }
    if (themeId === prev.themeId) setThemeId(settings.themeId);
    if (JSON.stringify(identity) === JSON.stringify(prev.identity)) {
      setIdentity(settings.identity);
    }
    if (JSON.stringify(kop) === JSON.stringify(prev.kopSurat)) {
      setKop(settings.kopSurat);
    } else {
      setKop((curr) => ({
        ...curr,
        logoLeftSize:
          curr.logoLeftSize === prev.kopSurat.logoLeftSize
            ? settings.kopSurat.logoLeftSize
            : curr.logoLeftSize,
        logoRightSize:
          curr.logoRightSize === prev.kopSurat.logoRightSize
            ? settings.kopSurat.logoRightSize
            : curr.logoRightSize,
        lineSpacing:
          curr.lineSpacing === prev.kopSurat.lineSpacing
            ? settings.kopSurat.lineSpacing
            : curr.lineSpacing,
      }));
    }
    if (teacherName === prev.teacherName) setTeacherName(settings.teacherName);
    if (teacherNip === prev.teacherNip) setTeacherNip(settings.teacherNip);
    if (schoolName === prev.schoolName) setSchoolName(settings.schoolName);
    if (email === prev.email) setEmail(settings.email);
    if (
      JSON.stringify(periodSlots) ===
      JSON.stringify(normalizeLessonPeriodSlots(prev.lessonPeriodSlots))
    ) {
      setPeriodSlots(normalizeLessonPeriodSlots(settings.lessonPeriodSlots));
    }
    if (
      JSON.stringify(breakSlots) ===
      JSON.stringify(normalizeLessonBreakSlots(prev.lessonBreakSlots))
    ) {
      setBreakSlots(normalizeLessonBreakSlots(settings.lessonBreakSlots));
    }

    prevSettingsRef.current = settings;
  }, [
    settings,
    academicYear,
    semester,
    signatureLocation,
    principalTitle,
    principalName,
    principalNip,
    principalSignatureImage,
    defaultSchoolStampImage,
    themeId,
    identity,
    kop,
    teacherName,
    teacherNip,
    schoolName,
    email,
    periodSlots,
    breakSlots,
  ]);

  // Interactive Detail Modals for Master Kelas, Master Mapel & Detail Siswa
  const [detailClass, setDetailClass] = useState<string | null>(null);
  const [detailSubject, setDetailSubject] = useState<string | null>(null);
  const [detailStudent, setDetailStudent] = useState<Student | null>(null);
  const [specialModalOpen, setSpecialModalOpen] = useState(false);
  const [specialModalInitialClass, setSpecialModalInitialClass] = useState<string | undefined>(
    undefined
  );

  // Sub-menu navigasi mendatar Pengaturan Sistem
  const [activeSubMenu, setActiveSubMenu] = useState<
    'identity' | 'period' | 'calendar' | 'profile' | 'kop' | 'master' | 'timetable' | 'audit' | 'backup'
  >('identity');

  // Kalender Akademik & Hari Efektif state
  const calYear = academicYear || db.session.academicYear;
  const calSemester = (semester || db.session.semester) as SemesterType;
  const [calRangeStart, setCalRangeStart] = useState<string>(
    () => getDefaultSemesterDateRange(calYear, calSemester).startDate
  );
  const [calRangeEnd, setCalRangeEnd] = useState<string>(
    () => getDefaultSemesterDateRange(calYear, calSemester).endDate
  );
  useEffect(() => {
    const defRange = getDefaultSemesterDateRange(calYear, calSemester);
    setCalRangeStart(defRange.startDate);
    setCalRangeEnd(defRange.endDate);
  }, [calYear, calSemester]);

  const [calCategoryFilter, setCalCategoryFilter] = useState<'ALL' | AcademicCalendarCategory>('ALL');
  const [calEditingId, setCalEditingId] = useState<string | null>(null);
  const [calForm, setCalForm] = useState<{
    title: string;
    startDate: string;
    endDate: string;
    category: AcademicCalendarCategory;
    isHoliday: boolean;
    description: string;
  }>(() => ({
    title: '',
    startDate: getTodayISO(),
    endDate: getTodayISO(),
    category: 'libur_nasional',
    isHoliday: true,
    description: '',
  }));

  const periodCalendarEvents = useMemo(() => {
    return (db.academicEvents || [])
      .filter(
        (ev) =>
          (!ev.academicYear || ev.academicYear === calYear) &&
          (!ev.semester || ev.semester === calSemester)
      )
      .sort((a, b) => a.startDate.localeCompare(b.startDate));
  }, [db.academicEvents, calYear, calSemester]);

  const filteredCalendarEvents = useMemo(() => {
    if (calCategoryFilter === 'ALL') return periodCalendarEvents;
    return periodCalendarEvents.filter((ev) => ev.category === calCategoryFilter);
  }, [periodCalendarEvents, calCategoryFilter]);

  const calEffectiveSummary = useMemo(
    () =>
      calculateEffectiveSchoolDays({
        startDate: calRangeStart,
        endDate: calRangeEnd,
        events: db.academicEvents,
        academicYear: calYear,
        semester: calSemester,
        effectiveDayMode: settings.effectiveDayMode || '5-hari',
      }),
    [
      calRangeStart,
      calRangeEnd,
      db.academicEvents,
      calYear,
      calSemester,
      settings.effectiveDayMode,
    ]
  );

  // Audit Log filter state
  const [auditSearch, setAuditSearch] = useState('');
  const [auditEntityFilter, setAuditEntityFilter] = useState<'ALL' | AuditLogEntity>('ALL');
  const [auditActionFilter, setAuditActionFilter] = useState<'ALL' | AuditLogAction>('ALL');

  const filteredAuditLogs = useMemo(() => {
    const q = auditSearch.trim().toLowerCase();
    return (db.auditLogs || []).filter((log) => {
      if (auditEntityFilter !== 'ALL' && log.entityType !== auditEntityFilter) return false;
      if (auditActionFilter !== 'ALL' && log.action !== auditActionFilter) return false;
      if (!q) return true;
      return (
        log.actorName.toLowerCase().includes(q) ||
        log.actorEmail.toLowerCase().includes(q) ||
        log.actorRole.toLowerCase().includes(q) ||
        log.summary.toLowerCase().includes(q) ||
        log.entityId.toLowerCase().includes(q)
      );
    });
  }, [db.auditLogs, auditSearch, auditEntityFilter, auditActionFilter]);

  const rombelStudents = useMemo(() => {
    if (!detailClass) return [];
    return getStudentsForClass(
      scopedDb.students,
      detailClass,
      settings.specialClassMemberships
    ).sort(compareStudentsByClassAndAbsent);
  }, [scopedDb.students, settings.specialClassMemberships, detailClass]);

  const subjectJournals = useMemo(() => {
    if (!detailSubject) return [];
    return scopedDb.journals
      .filter(
        (j) =>
          !isPlannedJournal(j) &&
          j.subject === detailSubject &&
          j.academicYear === db.session.academicYear &&
          j.semester === db.session.semester
      )
      .sort((a, b) => b.date.localeCompare(a.date));
  }, [scopedDb.journals, db.session.academicYear, db.session.semester, detailSubject]);

  const periodYearOptions = useMemo(() => {
    const set = new Set(collectAllAcademicYears(db));
    if (academicYear) set.add(academicYear);
    return Array.from(set).filter(Boolean).sort();
  }, [db, academicYear]);

  const periodArchiveRows = useMemo(() => summarizeDataByPeriod(db), [db]);

  const suggestedNextYear = useMemo(
    () => getNextAcademicYearSuggestion(periodYearOptions),
    [periodYearOptions]
  );

  const handleQuickAddAndActivateYear = () => {
    const cleanYear = quickNewYear.trim();
    if (!cleanYear) {
      onToast('info', 'Masukkan Tahun Ajaran baru terlebih dahulu (contoh: 2026/2027).');
      return;
    }
    const targetSem: SemesterType = quickNewSemester;
    setAcademicYear(cleanYear);
    setSemester(targetSem);
    setQuickNewYear('');
    if (onChangePeriod) {
      onChangePeriod(cleanYear, targetSem);
    } else {
      onUpdateSettings((prev) => {
        const years = Array.from(new Set([...prev.masterAcademicYears, cleanYear]))
          .filter(Boolean)
          .sort()
          .slice(-30);
        return {
          ...prev,
          academicYear: cleanYear,
          semester: targetSem,
          masterAcademicYears: years,
        };
      });
      onToast('success', `Tahun Ajaran ${cleanYear} (${targetSem}) ditambahkan & diaktifkan.`);
    }
  };

  const handleSwitchArchivedPeriod = (yr: string, sem: SemesterType) => {
    setAcademicYear(yr);
    setSemester(sem);
    if (onChangePeriod) {
      onChangePeriod(yr, sem);
    } else {
      onUpdateSettings((prev) => ({
        ...prev,
        academicYear: yr,
        semester: sem,
        masterAcademicYears: prev.masterAcademicYears.includes(yr)
          ? prev.masterAcademicYears
          : [...prev.masterAcademicYears, yr].slice(-30),
      }));
      onToast('success', `Periode aktif dibuka: TA ${yr} (${sem}).`);
    }
  };

  const handleConfirmClearPeriod = (row: {
    academicYear: string;
    semester: SemesterType;
    studentCount: number;
    teacherCount: number;
    scheduleCount: number;
    journalCount: number;
    gradeCount: number;
  }) => {
    if (!onClearPeriodData) return;
    onConfirm({
      title: `Kosongkan Data TA ${row.academicYear} (${row.semester})?`,
      description: `Tindakan ini hanya menghapus data pada periode TA ${row.academicYear} (${row.semester}) (${row.studentCount} siswa, ${row.teacherCount} guru, ${row.scheduleCount} jadwal, ${row.journalCount} jurnal, ${row.gradeCount} nilai) serta mengosongkan master kelas/mapel periode tersebut. Data pada semester atau tahun ajaran lain tetap aman.`,
      confirmLabel: 'Ya, Kosongkan Periode Ini',
      danger: true,
      onConfirm: () => {
        void onClearPeriodData(row.academicYear, row.semester)
          .then((res) => {
            onToast(
              'info',
              `Periode TA ${row.academicYear} (${row.semester}) dikosongkan (${res.deletedCount} catatan dihapus).`
            );
          })
          .catch((err) => {
            const msg = err instanceof Error ? err.message : 'Gagal mengosongkan data periode.';
            onToast('error', msg);
          });
      },
    });
  };

  const handleSaveIdentityAndTheme = (e: React.FormEvent) => {
    e.preventDefault();
    onUpdateSettings((prev) => ({
      ...prev,
      themeId,
      identity: {
        ...prev.identity,
        ...identity,
        webTitle: identity.webTitle.trim() || 'Portal E-Guru v10.2',
        sidebarTitle: identity.sidebarTitle.trim() || 'Portal E-Guru v10.2',
        loginTitle: identity.loginTitle.trim() || 'Selamat Datang',
      },
    }));
    onToast('success', 'Identitas Web, Sidebar, Halaman Login & Tema Portal berhasil disimpan.');
  };

  const handleQuickThemeSelect = (nextTheme: ThemeId) => {
    setThemeId(nextTheme);
    onUpdateSettings((prev) => ({
      ...prev,
      themeId: nextTheme,
    }));
    onToast('success', `Tema tampilan diubah ke "${PORTAL_THEMES[nextTheme].name}".`);
  };

  const handleSaveTimetable = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanedPeriods = normalizeLessonPeriodSlots(periodSlots);
    const cleanedBreaks = normalizeLessonBreakSlots(breakSlots);
    setPeriodSlots(cleanedPeriods);
    setBreakSlots(cleanedBreaks);
    onUpdateSettings((prev) => ({
      ...prev,
      lessonPeriodSlots: cleanedPeriods,
      lessonBreakSlots: cleanedBreaks,
    }));
    onToast(
      'success',
      `Master Jam Pelajaran Sekolah (${cleanedPeriods.length} JP, ${cleanedBreaks.length} istirahat) disimpan.`
    );
  };

  const handleAutoGeneratePeriodTimes = () => {
    const startMatch = quickFirstStart.trim().match(/^(\d{1,2}):(\d{2})$/);
    if (!startMatch) {
      onToast('error', 'Format jam mulai pertama tidak valid.');
      return;
    }
    const jpDur = Math.max(20, Math.min(90, Math.round(quickJpMinutes || 45)));
    let cursorMin = Number(startMatch[1]) * 60 + Number(startMatch[2]);

    const parseRangeDuration = (rangeStr: string): number => {
      const m = rangeStr.match(/(\d{1,2})[:.](\d{2})\s*[-–—]\s*(\d{1,2})[:.](\d{2})/);
      if (!m) return 15;
      const a = Number(m[1]) * 60 + Number(m[2]);
      const b = Number(m[3]) * 60 + Number(m[4]);
      return b > a ? b - a : 15;
    };
    const toClock = (mins: number) => {
      const clamped = Math.max(0, Math.min(23 * 60 + 59, mins));
      return `${String(Math.floor(clamped / 60)).padStart(2, '0')}:${String(clamped % 60).padStart(2, '0')}`;
    };

    const sortedPeriods = [...periodSlots].sort((a, b) => a.period - b.period);
    const updatedBreaks = [...breakSlots];
    const nextPeriods: LessonPeriodSlot[] = sortedPeriods.map((slot) => {
      const startStr = toClock(cursorMin);
      const endMin = cursorMin + jpDur;
      const endStr = toClock(endMin);
      cursorMin = endMin;

      const breaksAfter = updatedBreaks.filter((b) => b.afterPeriod === slot.period);
      breaksAfter.forEach((brk) => {
        const dur = parseRangeDuration(brk.timeRange);
        const bStart = toClock(cursorMin);
        const bEnd = toClock(cursorMin + dur);
        brk.timeRange = `${bStart} - ${bEnd}`;
        cursorMin += dur;
      });

      return {
        ...slot,
        startTime: startStr,
        endTime: endStr,
      };
    });

    setPeriodSlots(nextPeriods);
    setBreakSlots(updatedBreaks);
    onToast('info', `Jam reguler ${nextPeriods.length} JP (${jpDur} menit/JP) berhasil dihitung.`);
  };

  const handleResetTimetableDefault = () => {
    setPeriodSlots(DEFAULT_LESSON_PERIOD_SLOTS.map((s) => ({ ...s })));
    setBreakSlots(DEFAULT_LESSON_BREAK_SLOTS.map((b) => ({ ...b })));
    onToast('info', 'Master jam pelajaran dikembalikan ke jadwal standar (belum disimpan).');
  };

  const handleSidebarLogoUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      onToast('error', 'Ukuran logo maksimal 2 MB.');
      return;
    }
    const result = await compressImageFileToDataUrl(file, 360, 180000);
    setIdentity((prev) => ({ ...prev, sidebarLogo: result }));
    onToast('success', 'Logo sidebar berhasil diunggah. Klik Simpan Identitas Portal.');
  };

  const handleStampUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      onToast('error', 'Ukuran stempel maksimal 2 MB.');
      return;
    }
    const result = await compressImageFileToDataUrl(file, 360, 180000);
    setDefaultSchoolStampImage(result);
    onToast('success', 'Stempel sekolah default berhasil diunggah. Klik Simpan untuk menerapkan.');
  };

  const handleSavePeriodAndOfficials = (e: React.FormEvent) => {
    e.preventDefault();
    if (!academicYear || !semester) {
      onToast('error', 'Pilih Tahun Ajaran dan Semester Aktif terlebih dahulu.');
      return;
    }
    onUpdateSettings((prev) => {
      const mergedYears = Array.from(new Set([...prev.masterAcademicYears, academicYear.trim()]))
        .filter(Boolean)
        .sort()
        .slice(-30);
      return {
        ...prev,
        academicYear,
        semester,
        masterAcademicYears: mergedYears,
        signatureLocation: signatureLocation.trim(),
        principalTitle: principalTitle.trim(),
        principalName: principalName.trim(),
        principalNip: principalNip.trim(),
        principalSignatureImage,
        defaultSchoolStampImage,
      };
    });
    onToast('success', 'Pengaturan periode aktif, pejabat, TTD Kepsek & stempel berhasil disimpan.');
  };

  const handleSaveKopSurat = (e: React.FormEvent) => {
    e.preventDefault();
    onUpdateSettings((prev) => ({
      ...prev,
      kopSurat: normalizeKopSurat(
        {
          ...kop,
          fontFamily: kop.fontFamily || 'Times New Roman',
        },
        prev.kopSurat
      ),
    }));
    onToast('success', 'Pengaturan Kop Surat Dinas berhasil disimpan.');
  };

  const updateKopLineStyle = (
    key: KopLineKey,
    patch: Partial<KopLineStyle>
  ) => {
    setKop((prev) => {
      const current = resolveKopLineStyle(prev, key);
      return {
        ...prev,
        lineStyles: {
          ...(prev.lineStyles || {}),
          [key]: { ...current, ...patch },
        },
      };
    });
  };

  const applyKopAlignAll = (align: KopTextAlign) => {
    setKop((prev) => {
      const nextStyles = { ...(prev.lineStyles || {}) } as Record<KopLineKey, KopLineStyle>;
      KOP_LINE_KEYS.forEach((k) => {
        nextStyles[k] = { ...resolveKopLineStyle(prev, k), align };
      });
      return { ...prev, lineStyles: nextStyles };
    });
  };

  const handleLogoUpload = async (
    side: 'logoLeft' | 'logoRight',
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      onToast('error', 'Ukuran file logo maksimal 2 MB.');
      return;
    }
    const result = await compressImageFileToDataUrl(file, 360, 180000);
    setKop((prev) => ({ ...prev, [side]: result }));
    onToast(
      'success',
      `Logo ${side === 'logoLeft' ? 'kiri' : 'kanan'} kop surat berhasil diunggah. Klik Simpan Pengaturan Kop Surat.`
    );
  };

  const handleSaveProfileAccount = (e: React.FormEvent) => {
    e.preventDefault();
    if (!teacherName.trim() || !email.trim()) {
      onToast('error', 'Nama Guru dan Email wajib diisi.');
      return;
    }
    onUpdateSettings((prev) => ({
      ...prev,
      teacherName: teacherName.trim(),
      teacherNip: teacherNip.trim(),
      schoolName: schoolName.trim(),
      email: email.trim(),
    }));
    onToast('success', 'Profil guru & identitas sekolah berhasil diperbarui.');
  };

  // Master Data Handlers
  const addMasterItem = (key: MasterKey, value: string) => {
    onUpdateSettings((prev) => {
      if (prev[key].some((v) => v.toLowerCase() === value.toLowerCase())) {
        onToast('info', `"${value}" sudah ada dalam daftar.`);
        return prev;
      }
      onToast('success', `"${value}" ditambahkan.`);
      return { ...prev, [key]: [...prev[key], value] };
    });
  };

  const batchAddMasterItems = (
    key: MasterKey,
    values: string[],
    sourceLabel?: string
  ): number => {
    const existingLower = new Set(settings[key].map((v) => v.toLowerCase()));
    const toAdd: string[] = [];
    const seenLower = new Set<string>();

    for (const raw of values) {
      const cleaned = raw.trim();
      if (!cleaned) continue;
      const lower = cleaned.toLowerCase();
      if (existingLower.has(lower) || seenLower.has(lower)) continue;
      seenLower.add(lower);
      toAdd.push(cleaned);
    }

    if (toAdd.length === 0) {
      onToast('info', 'Semua item dalam daftar impor sudah ada.');
      return 0;
    }

    onUpdateSettings((prev) => {
      const currLower = new Set(prev[key].map((v) => v.toLowerCase()));
      const filtered = toAdd.filter((v) => !currLower.has(v.toLowerCase()));
      return { ...prev, [key]: [...prev[key], ...filtered] };
    });
    onToast(
      'success',
      `${toAdd.length} item baru berhasil diimpor${sourceLabel ? ` dari ${sourceLabel}` : ''}.`
    );
    return toAdd.length;
  };

  const renameMasterItem = (key: MasterKey, index: number, nextValue: string) => {
    const oldName = settings[key][index];
    onUpdateSettings((prev) => {
      const prevOld = prev[key][index];
      const nextList = prev[key].map((item, i) => (i === index ? nextValue : item));
      if (key === 'masterClasses' && prevOld && prev.specialClassMemberships?.[prevOld]) {
        const nextSpecial = { ...prev.specialClassMemberships };
        const members = nextSpecial[prevOld];
        delete nextSpecial[prevOld];
        if (!nextSpecial[nextValue]) {
          nextSpecial[nextValue] = members;
        }
        return { ...prev, [key]: nextList, specialClassMemberships: nextSpecial };
      }
      return { ...prev, [key]: nextList };
    });

    if (oldName && oldName !== nextValue && onBatchUpdateTeachers) {
      const updatedTeachers: Teacher[] = [];
      if (key === 'masterClasses') {
        scopedDb.teachers.forEach((t) => {
          const res = renameClassInTeacher(t, oldName, nextValue);
          if (res.changed) updatedTeachers.push(res.teacher);
        });
      } else if (key === 'masterSubjects') {
        scopedDb.teachers.forEach((t) => {
          const res = renameSubjectInTeacher(t, oldName, nextValue);
          if (res.changed) updatedTeachers.push(res.teacher);
        });
      }
      if (updatedTeachers.length > 0) {
        onBatchUpdateTeachers(updatedTeachers);
      }
    }

    onToast('success', 'Item master data diperbarui.');
  };

  const deleteMasterItem = (key: MasterKey, index: number) => {
    const removed = settings[key][index];
    onUpdateSettings((prev) => {
      const prevRemoved = prev[key][index];
      const nextList = prev[key].filter((_, i) => i !== index);
      if (key === 'masterClasses' && prevRemoved && prev.specialClassMemberships?.[prevRemoved]) {
        const nextSpecial = { ...prev.specialClassMemberships };
        delete nextSpecial[prevRemoved];
        return { ...prev, [key]: nextList, specialClassMemberships: nextSpecial };
      }
      return { ...prev, [key]: nextList };
    });

    if (key === 'masterClasses' && removed && onBatchUpdateTeachers) {
      const updatedTeachers: Teacher[] = [];
      scopedDb.teachers.forEach((t) => {
        const res = removeClassFromTeacher(t, removed);
        if (res.changed) updatedTeachers.push(res.teacher);
      });
      if (updatedTeachers.length > 0) {
        onBatchUpdateTeachers(updatedTeachers);
      }
    }

    onToast('info', 'Item dihapus dari master data.');
  };

  const batchDeleteMasterItems = (key: MasterKey, indices: number[]) => {
    const idxSet = new Set(indices);
    const removedNames = settings[key].filter((_, i) => idxSet.has(i));
    onUpdateSettings((prev) => {
      const prevRemovedNames = prev[key].filter((_, i) => idxSet.has(i));
      const nextList = prev[key].filter((_, i) => !idxSet.has(i));
      if (key === 'masterClasses' && prev.specialClassMemberships) {
        const nextSpecial = { ...prev.specialClassMemberships };
        let changed = false;
        prevRemovedNames.forEach((name) => {
          if (name in nextSpecial) {
            delete nextSpecial[name];
            changed = true;
          }
        });
        if (changed) {
          return { ...prev, [key]: nextList, specialClassMemberships: nextSpecial };
        }
      }
      return { ...prev, [key]: nextList };
    });

    if (key === 'masterClasses' && removedNames.length > 0 && onBatchUpdateTeachers) {
      const updatedTeachers: Teacher[] = [];
      scopedDb.teachers.forEach((t) => {
        let cur = t;
        let anyChanged = false;
        removedNames.forEach((cls) => {
          const res = removeClassFromTeacher(cur, cls);
          if (res.changed) {
            cur = res.teacher;
            anyChanged = true;
          }
        });
        if (anyChanged) updatedTeachers.push(cur);
      });
      if (updatedTeachers.length > 0) {
        onBatchUpdateTeachers(updatedTeachers);
      }
    }

    onToast('info', `${indices.length} item terpilih berhasil dihapus.`);
  };

  const reorderMasterItem = (key: MasterKey, nextItems: string[]) => {
    onUpdateSettings((prev) => ({
      ...prev,
      [key]: nextItems,
    }));
  };

  // Backup JSON
  const handleExportJson = () => {
    const blob = new Blob([JSON.stringify(db, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Backup_Portal_E-Guru_${getTodayISO()}.json`;
    a.click();
    URL.revokeObjectURL(url);
    onToast('success', 'File backup JSON berhasil diunduh.');
  };

  // Restore JSON
  const handleImportJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as PortalDatabase;
      if (!parsed || !parsed.settings || !Array.isArray(parsed.students)) {
        onToast('error', 'Format file backup JSON tidak valid.');
        return;
      }
      onConfirm({
        title: 'Simpan & Pulihkan Data Backup JSON?',
        description: `File "${file.name}" berisi ${parsed.students.length} siswa, ${(parsed.teachers || []).length} guru, dan ${(parsed.journals || []).length} jurnal. Simpan dan timpa seluruh data Cloud Firestore dengan backup ini?`,
        confirmLabel: 'Ya, Simpan & Pulihkan',
        onConfirm: () => {
          onRestoreDatabase(parsed);
          setAcademicYear(parsed.settings.academicYear);
          setSemester(parsed.settings.semester);
          setSignatureLocation(parsed.settings.signatureLocation);
          setPrincipalTitle(parsed.settings.principalTitle);
          setPrincipalName(parsed.settings.principalName);
          setPrincipalNip(parsed.settings.principalNip);
          setPrincipalSignatureImage(parsed.settings.principalSignatureImage || '');
          setDefaultSchoolStampImage(parsed.settings.defaultSchoolStampImage || '');
          if (parsed.settings.themeId) setThemeId(parsed.settings.themeId);
          if (parsed.settings.identity) setIdentity(parsed.settings.identity);
          setKop(normalizeKopSurat(parsed.settings.kopSurat, settings.kopSurat));
          setTeacherName(parsed.settings.teacherName);
          setTeacherNip(parsed.settings.teacherNip);
          setSchoolName(parsed.settings.schoolName);
          setEmail(parsed.settings.email);
          onToast('success', `Backup "${file.name}" berhasil dipulihkan & disimpan ke Cloud Firestore.`);
        },
        onCancel: () => {
          onToast('info', `Pemulihan backup "${file.name}" dibatalkan, data tidak diubah.`);
        },
      });
    } catch {
      onToast('error', 'Gagal membaca file JSON backup.');
    } finally {
      if (restoreInputRef.current) restoreInputRef.current.value = '';
    }
  };

  const handleResetLocal = () => {
    onConfirm({
      title: 'Reset Seluruh Data Sekolah',
      description:
        'Tindakan ini akan menghapus seluruh data siswa, guru, jadwal, jurnal mengajar, dan nilai dari Cloud Firestore lalu mengembalikan pengaturan standar.',
      confirmLabel: 'Ya, Reset Semua Data',
      danger: true,
      onConfirm: () => {
        onResetAllData();
        onToast('info', 'Seluruh data operasional di Cloud Firestore telah direset.');
      },
    });
  };

  const resetCalForm = () => {
    const today = getTodayISO();
    setCalEditingId(null);
    setCalForm({
      title: '',
      startDate: today,
      endDate: today,
      category: 'libur_nasional',
      isHoliday: true,
      description: '',
    });
  };

  const handleSaveCalendarEvent = (e: React.FormEvent) => {
    e.preventDefault();
    if (!onUpsertAcademicEvent) return;
    const cleanTitle = calForm.title.trim();
    if (!cleanTitle || !calForm.startDate) {
      onToast('error', 'Judul agenda dan tanggal mulai wajib diisi.');
      return;
    }
    const startIso = calForm.startDate;
    const endIso =
      calForm.endDate && calForm.endDate >= startIso ? calForm.endDate : startIso;
    onUpsertAcademicEvent({
      id: calEditingId || `cal-${Date.now()}`,
      title: cleanTitle,
      startDate: startIso,
      endDate: endIso,
      category: calForm.category,
      isHoliday: calForm.isHoliday,
      academicYear: calYear,
      semester: calSemester,
      description: calForm.description.trim(),
      updatedAt: new Date().toISOString(),
    });
    onToast(
      'success',
      calEditingId
        ? `Agenda "${cleanTitle}" diperbarui.`
        : `Agenda "${cleanTitle}" ditambahkan ke Kalender Akademik.`
    );
    resetCalForm();
  };

  const handleLoadPresetCalendarEvents = () => {
    if (!onImportAcademicEventsBatch) return;
    const presets = getPresetCalendarEventsForPeriod(calYear, calSemester);
    const added = onImportAcademicEventsBatch(presets);
    if (added > 0) {
      onToast(
        'success',
        `${added} hari libur nasional & agenda PTS/PAS preset ditambahkan untuk TA ${calYear} (${calSemester}).`
      );
    } else {
      onToast(
        'info',
        `Seluruh agenda preset TA ${calYear} (${calSemester}) sudah ada di kalender.`
      );
    }
  };

  const handleDeleteCalendarEvent = (ev: AcademicCalendarEvent) => {
    if (!onDeleteAcademicEvent) return;
    onConfirm({
      title: 'Hapus Agenda Kalender?',
      description: `Agenda "${ev.title}" (${formatShortDateId(ev.startDate)}) akan dihapus dari kalender akademik.`,
      confirmLabel: 'Hapus Agenda',
      danger: true,
      onConfirm: () => {
        onDeleteAcademicEvent(ev.id);
        if (calEditingId === ev.id) resetCalForm();
        onToast('info', `Agenda "${ev.title}" dihapus.`);
      },
    });
  };

  const handleExportAuditLogsXlsx = () => {
    const headers = [
      'No',
      'Waktu',
      'Pelaku',
      'Email',
      'Peran',
      'Aksi',
      'Entitas',
      'ID Entitas',
      'Ringkasan',
      'Tahun Ajaran',
      'Semester',
    ];
    const rows: (string | number)[][] =
      filteredAuditLogs.length > 0
        ? filteredAuditLogs.map((log, idx) => [
            idx + 1,
            new Date(log.timestamp).toLocaleString('id-ID'),
            log.actorName,
            log.actorEmail,
            log.actorRole,
            log.action,
            log.entityType,
            log.entityId,
            log.summary,
            log.academicYear || '-',
            log.semester || '-',
          ])
        : [['-', '-', '-', '-', '-', '-', '-', '-', 'Belum ada catatan aktivitas', '-', '-']];
    exportRowsToXlsx(
      'Audit Log',
      headers,
      rows,
      `Audit_Log_Portal_EGuru_${getTodayISO()}.xlsx`
    );
    onToast('success', 'Riwayat aktivitas (Audit Log) berhasil diekspor ke Excel.');
  };

  if (!isSessionAdmin(db.session)) {
    return (
      <div className="bg-white border border-slate-200 rounded-2xl p-8 text-center space-y-2">
        <Lock className="w-8 h-8 text-rose-500 mx-auto" />
        <h2 className="text-base font-bold text-slate-900">Akses Khusus Administrator</h2>
        <p className="text-xs sm:text-sm text-slate-600 max-w-lg mx-auto">
          Menu Pengaturan Sistem, Kop Surat, Master Data, dan Backup hanya dapat dikelola oleh Administrator sekolah.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Sub-menu Mendatar Pengaturan Sistem */}
      <nav
        aria-label="Sub-menu Pengaturan Sistem"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex flex-nowrap sm:flex-wrap items-center gap-1.5 overflow-x-auto no-scrollbar"
      >
        <button
          type="button"
          onClick={() => setActiveSubMenu('identity')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'identity'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <Globe className="w-4 h-4 shrink-0" />
          <span>Identitas &amp; Tema</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('period')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'period'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <CalendarRange className="w-4 h-4 shrink-0" />
          <span>Periode &amp; Pejabat</span>
          <span
            className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
              activeSubMenu === 'period'
                ? 'bg-white/20 text-white'
                : 'bg-indigo-50 text-indigo-700'
            }`}
          >
            {academicYear || db.session.academicYear}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('calendar')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'calendar'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <CalendarDays className="w-4 h-4 shrink-0" />
          <span>Kalender Akademik</span>
          <span
            className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
              activeSubMenu === 'calendar'
                ? 'bg-white/20 text-white'
                : 'bg-indigo-50 text-indigo-700'
            }`}
          >
            {periodCalendarEvents.length}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('profile')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'profile'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <Building2 className="w-4 h-4 shrink-0" />
          <span>Profil &amp; Sekolah</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('kop')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'kop'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <FileText className="w-4 h-4 shrink-0" />
          <span>Kop Surat Dinas</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('master')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'master'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <Layers className="w-4 h-4 shrink-0" />
          <span>Master Data</span>
          <span
            className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
              activeSubMenu === 'master'
                ? 'bg-white/20 text-white'
                : 'bg-indigo-50 text-indigo-700'
            }`}
          >
            {settings.masterClasses.length + settings.masterSubjects.length}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('timetable')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'timetable'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <Clock className="w-4 h-4 shrink-0" />
          <span>Jam Pelajaran</span>
          <span
            className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
              activeSubMenu === 'timetable'
                ? 'bg-white/20 text-white'
                : 'bg-indigo-50 text-indigo-700'
            }`}
          >
            {periodSlots.length} JP
          </span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('audit')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'audit'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <History className="w-4 h-4 shrink-0" />
          <span>Audit Log</span>
          <span
            className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
              activeSubMenu === 'audit'
                ? 'bg-white/20 text-white'
                : 'bg-indigo-50 text-indigo-700'
            }`}
          >
            {(db.auditLogs || []).length}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubMenu('backup')}
          className={`px-3.5 py-2 min-h-[44px] sm:min-h-0 app-pressable rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
            activeSubMenu === 'backup'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-700 hover:bg-slate-100'
          }`}
        >
          <Database className="w-4 h-4 shrink-0" />
          <span>Backup &amp; Sinkron</span>
        </button>
      </nav>

      {/* Row 0: Identitas Web, Sidebar, Halaman Login & Pilihan Tema Portal */}
      {activeSubMenu === 'identity' && (
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
        <section className="xl:col-span-7 bg-white border border-slate-200 rounded-xl overflow-hidden flex flex-col">
          <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
            <Globe className="w-5 h-5 text-indigo-600 shrink-0" />
            <div>
              <h2 className="text-base font-bold text-slate-900">
                Identitas Web, Sidebar & Halaman Login
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Sesuaikan judul tab browser, teks & logo sidebar, serta sapaan pada halaman Login
              </p>
            </div>
          </div>

          <form onSubmit={handleSaveIdentityAndTheme} className="p-5 space-y-4 flex-1 flex flex-col justify-between">
            <div className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="id-web-title" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Judul Tab Browser (Web Title)
                  </label>
                  <input
                    id="id-web-title"
                    type="text"
                    value={identity.webTitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, webTitle: e.target.value }))}
                    placeholder="Portal E-Guru v10.2"
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="id-web-sub" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Subjudul Aplikasi
                  </label>
                  <input
                    id="id-web-sub"
                    type="text"
                    value={identity.webSubtitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, webSubtitle: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="id-side-title" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Nama Brand Sidebar
                  </label>
                  <input
                    id="id-side-title"
                    type="text"
                    value={identity.sidebarTitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, sidebarTitle: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="id-side-sub" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Subjudul Sidebar
                  </label>
                  <input
                    id="id-side-sub"
                    type="text"
                    value={identity.sidebarSubtitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, sidebarSubtitle: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="id-login-title" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Judul Halaman Login
                  </label>
                  <input
                    id="id-login-title"
                    type="text"
                    value={identity.loginTitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, loginTitle: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="id-login-sub" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Subjudul Halaman Login
                  </label>
                  <input
                    id="id-login-sub"
                    type="text"
                    value={identity.loginSubtitle}
                    onChange={(e) => setIdentity((p) => ({ ...p, loginSubtitle: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-center">
                <div>
                  <label htmlFor="id-login-foot" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Catatan Kaki Login
                  </label>
                  <input
                    id="id-login-foot"
                    type="text"
                    value={identity.loginFooterNote}
                    onChange={(e) => setIdentity((p) => ({ ...p, loginFooterNote: e.target.value }))}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>

                <div>
                  <span className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Logo Sidebar & Login
                  </span>
                  <div className="flex items-center gap-2">
                    <div className="w-10 h-10 rounded-lg border border-slate-200 bg-slate-50 flex items-center justify-center overflow-hidden shrink-0">
                      {identity.sidebarLogo ? (
                        <img src={identity.sidebarLogo} alt="Logo" className="max-w-full max-h-full object-contain" />
                      ) : (
                        <span className="text-[10px] text-slate-400">Ikon</span>
                      )}
                    </div>
                    <label className="cursor-pointer px-3 py-2 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5">
                      <ImagePlus className="w-3.5 h-3.5 text-indigo-600" />
                      Unggah Logo
                      <input type="file" accept="image/*" className="hidden" onChange={handleSidebarLogoUpload} />
                    </label>
                    {identity.sidebarLogo && (
                      <button
                        type="button"
                        onClick={() => {
                          setIdentity((p) => ({ ...p, sidebarLogo: '' }));
                          onToast('info', 'Logo sidebar dihapus dari pratinjau.');
                        }}
                        className="px-2.5 py-2 rounded-lg text-xs text-rose-600 hover:bg-rose-50"
                      >
                        Reset
                      </button>
                    )}
                  </div>
                </div>
              </div>
            </div>

            <div className="pt-2 flex justify-end">
              <button
                type="submit"
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center gap-2"
              >
                <Save className="w-4 h-4" />
                Simpan Identitas Portal
              </button>
            </div>
          </form>
        </section>

        {/* Pilihan Tema Tampilan Portal */}
        <section className="xl:col-span-5 bg-white border border-slate-200 rounded-xl overflow-hidden flex flex-col">
          <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
            <Palette className="w-5 h-5 text-indigo-600 shrink-0" />
            <div>
              <h2 className="text-base font-bold text-slate-900">Pilihan Tema Tampilan Portal</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Klik tema untuk menerapkan tampilan warna sidebar, aksen, dan mode malam seketika
              </p>
            </div>
          </div>

          <div className="p-5 space-y-2.5 flex-1">
            {(Object.keys(PORTAL_THEMES) as ThemeId[]).map((id) => {
              const t = PORTAL_THEMES[id];
              const selected = themeId === id;
              return (
                <button
                  key={id}
                  type="button"
                  onClick={() => handleQuickThemeSelect(id)}
                  className={`w-full text-left p-3 rounded-xl border transition-all flex items-center justify-between gap-3 ${
                    selected
                      ? 'border-indigo-600 bg-indigo-50/60 ring-2 ring-indigo-600/20'
                      : 'border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <div className="flex items-center -space-x-1.5 shrink-0">
                      <span
                        className="w-6 h-6 rounded-full border-2 border-white shadow-xs"
                        style={{ backgroundColor: t.swatchSidebar }}
                      />
                      <span
                        className="w-6 h-6 rounded-full border-2 border-white shadow-xs"
                        style={{ backgroundColor: t.swatchPrimary }}
                      />
                    </div>
                    <div className="min-w-0">
                      <p className="text-xs sm:text-sm font-bold text-slate-900 truncate">
                        {t.name}
                      </p>
                      <p className="text-[11px] text-slate-500 truncate">{t.description}</p>
                    </div>
                  </div>
                  {selected && (
                    <span className="w-6 h-6 rounded-full bg-indigo-600 text-white flex items-center justify-center shrink-0">
                      <Check className="w-3.5 h-3.5" />
                    </span>
                  )}
                </button>
              );
            })}
          </div>
        </section>
      </div>
      )}

      {/* Pengaturan Periode Aktif & Pejabat */}
      {activeSubMenu === 'period' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden flex flex-col">
          <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
            <CalendarRange className="w-5 h-5 text-indigo-600 shrink-0" />
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Periode Aktif &amp; Pejabat Pengesah
                </h2>
                <span className="text-xs text-slate-500">
                  · TA {academicYear} ({semester})
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Menentukan tahun ajaran aktif serta identitas Kepala Sekolah pada dokumen cetak
              </p>
            </div>
          </div>
          <form onSubmit={handleSavePeriodAndOfficials} className="p-5 space-y-4 flex-1 flex flex-col justify-between">
            <div className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="set-year" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Tahun Ajaran Aktif
                  </label>
                  <select
                    id="set-year"
                    value={academicYear}
                    onChange={(e) => setAcademicYear(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Tahun Ajaran--</option>
                    {periodYearOptions.map((yr) => (
                      <option key={yr} value={yr}>
                        {yr}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label htmlFor="set-sem" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Semester Aktif
                  </label>
                  <select
                    id="set-sem"
                    value={semester}
                    onChange={(e) => setSemester(e.target.value as SemesterType | '')}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Semester--</option>
                    <option value="Ganjil">Ganjil</option>
                    <option value="Genap">Genap</option>
                  </select>
                </div>
              </div>

              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-3">
                <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
                  <div>
                    <p className="text-xs font-bold text-slate-800">
                      Manajemen Tahun Ajaran, Semester Baru &amp; Tarik Data
                    </p>
                    <p className="text-[11px] text-slate-500">
                      Setiap semester &amp; tahun ajaran tersimpan terpisah. Periode baru dimulai bersih dan Admin dapat menarik data lama sesuai kebutuhan.
                    </p>
                  </div>
                  {onPullDataBetweenPeriods && (
                    <button
                      type="button"
                      onClick={() =>
                        setTransferModalState({
                          open: true,
                          targetPeriod: {
                            academicYear: academicYear || db.session.academicYear,
                            semester: (semester || db.session.semester) as SemesterType,
                          },
                        })
                      }
                      className="px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Tarik Data Periode Lama</span>
                    </button>
                  )}
                </div>

                <div className="flex flex-col sm:flex-row sm:flex-nowrap items-stretch sm:items-center gap-2">
                  <input
                    type="text"
                    value={quickNewYear}
                    onChange={(e) => setQuickNewYear(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        handleQuickAddAndActivateYear();
                      }
                    }}
                    placeholder={`Tahun ajaran baru (contoh: ${suggestedNextYear})`}
                    aria-label="Tahun ajaran baru"
                    className="flex-1 min-w-0 sm:min-w-[160px] px-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  />
                  <div className="flex items-center gap-2">
                    <select
                      value={quickNewSemester}
                      onChange={(e) => setQuickNewSemester(e.target.value as SemesterType)}
                      aria-label="Semester baru"
                      className="flex-1 sm:flex-none px-2.5 py-1.5 text-xs font-semibold border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    >
                      <option value="Ganjil">Ganjil</option>
                      <option value="Genap">Genap</option>
                    </select>
                    <button
                      type="button"
                      onClick={handleQuickAddAndActivateYear}
                      className="flex-1 sm:flex-none justify-center min-h-[44px] sm:min-h-0 app-pressable px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap shrink-0"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Mulai Baru</span>
                    </button>
                  </div>
                </div>

                <div className="max-h-56 overflow-y-auto table-scroll divide-y divide-slate-200/70 rounded-lg border border-slate-200 bg-white">
                  {periodArchiveRows.map((row) => {
                    const isActive =
                      row.academicYear === db.session.academicYear &&
                      row.semester === db.session.semester;
                    const hasAnyData =
                      row.studentCount > 0 ||
                      row.teacherCount > 0 ||
                      row.scheduleCount > 0 ||
                      row.journalCount > 0 ||
                      row.gradeCount > 0 ||
                      row.masterClassCount > 0;
                    return (
                      <div
                        key={`${row.academicYear}-${row.semester}`}
                        className={`px-3 py-2 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs ${
                          isActive ? 'bg-indigo-50/60' : 'hover:bg-slate-50'
                        }`}
                      >
                        <div className="min-w-0">
                          <div className="flex items-center gap-2">
                            <span className="font-bold text-slate-900">
                              TA {row.academicYear} · {row.semester}
                            </span>
                            {isActive && (
                              <span className="px-1.5 py-0.5 rounded bg-indigo-600 text-white text-[10px] font-semibold">
                                Aktif
                              </span>
                            )}
                          </div>
                          <p className="text-[11px] text-slate-500 font-mono-tabular mt-0.5">
                            {row.studentCount} Siswa · {row.teacherCount} Guru · {row.scheduleCount} Jadwal ·{' '}
                            {row.journalCount} Jurnal · {row.gradeCount} Nilai
                          </p>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {!isActive && (
                            <button
                              type="button"
                              onClick={() => handleSwitchArchivedPeriod(row.academicYear, row.semester)}
                              className="px-2.5 py-1 rounded-md border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[11px] font-semibold whitespace-nowrap"
                            >
                              Buka
                            </button>
                          )}
                          {onPullDataBetweenPeriods && (
                            <button
                              type="button"
                              onClick={() =>
                                setTransferModalState({
                                  open: true,
                                  targetPeriod: {
                                    academicYear: row.academicYear,
                                    semester: row.semester,
                                  },
                                })
                              }
                              className="px-2.5 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 text-[11px] font-semibold whitespace-nowrap"
                              title={`Tarik data dari periode lain ke TA ${row.academicYear} (${row.semester})`}
                            >
                              Tarik Data
                            </button>
                          )}
                          {onClearPeriodData && hasAnyData && (
                            <button
                              type="button"
                              onClick={() => handleConfirmClearPeriod(row)}
                              className="px-2 py-1 rounded-md border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-[11px] font-semibold whitespace-nowrap"
                              title={`Kosongkan data TA ${row.academicYear} (${row.semester})`}
                            >
                              Kosongkan
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="set-loc" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Lokasi Tanda Tangan
                  </label>
                  <input
                    id="set-loc"
                    type="text"
                    value={signatureLocation}
                    onChange={(e) => setSignatureLocation(e.target.value)}
                    placeholder="Contoh: Kudus"
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="set-ptitle" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Jabatan Pejabat
                  </label>
                  <input
                    id="set-ptitle"
                    type="text"
                    value={principalTitle}
                    onChange={(e) => setPrincipalTitle(e.target.value)}
                    placeholder="Kepala Sekolah"
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="set-pname" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Nama Kepala Sekolah
                  </label>
                  <input
                    id="set-pname"
                    type="text"
                    value={principalName}
                    onChange={(e) => setPrincipalName(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="set-pnip" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    NIP Kepala Sekolah
                  </label>
                  <input
                    id="set-pnip"
                    type="text"
                    value={principalNip}
                    onChange={(e) => setPrincipalNip(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              {/* TTD Kepala Sekolah & Stempel Sekolah Default */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
                <div className="border border-slate-200 rounded-xl p-3 space-y-2">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold text-slate-700">TTD Kepala Sekolah</span>
                    {principalSignatureImage && (
                      <button
                        type="button"
                        onClick={() => {
                          setPrincipalSignatureImage('');
                          onToast('info', 'TTD Kepala Sekolah dihapus dari pratinjau.');
                        }}
                        className="text-[11px] text-rose-600 hover:underline"
                      >
                        Hapus
                      </button>
                    )}
                  </div>
                  <div className="h-16 rounded-lg bg-slate-50 border border-dashed border-slate-300 flex items-center justify-center p-1.5 overflow-hidden">
                    {principalSignatureImage ? (
                      <img
                        src={principalSignatureImage}
                        alt="TTD Kepala Sekolah"
                        className="max-h-full max-w-full object-contain"
                      />
                    ) : (
                      <span className="text-[11px] text-slate-400">Belum ada TTD</span>
                    )}
                  </div>
                  <button
                    type="button"
                    onClick={() => setSigModalOpen(true)}
                    className="w-full px-2.5 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5"
                  >
                    <PenLine className="w-3.5 h-3.5" />
                    Gambar / Unggah TTD
                  </button>
                </div>

                <div className="border border-slate-200 rounded-xl p-3 space-y-2">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold text-slate-700">Stempel Sekolah Default</span>
                    {defaultSchoolStampImage && (
                      <button
                        type="button"
                        onClick={() => {
                          setDefaultSchoolStampImage('');
                          onToast('info', 'Stempel sekolah dihapus dari pratinjau.');
                        }}
                        className="text-[11px] text-rose-600 hover:underline"
                      >
                        Hapus
                      </button>
                    )}
                  </div>
                  <div className="h-16 rounded-lg bg-slate-50 border border-dashed border-slate-300 flex items-center justify-center p-1.5 overflow-hidden">
                    {defaultSchoolStampImage ? (
                      <img
                        src={defaultSchoolStampImage}
                        alt="Stempel Sekolah"
                        className="max-h-full max-w-full object-contain"
                      />
                    ) : (
                      <span className="text-[11px] text-slate-400">Belum ada Stempel</span>
                    )}
                  </div>
                  <label className="cursor-pointer w-full px-2.5 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5">
                    <Stamp className="w-3.5 h-3.5 text-indigo-600" />
                    Unggah Stempel PNG
                    <input type="file" accept="image/*" className="hidden" onChange={handleStampUpload} />
                  </label>
                </div>
              </div>
            </div>

            <div className="pt-2 flex justify-end">
              <button
                type="submit"
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center gap-2"
              >
                <Save className="w-4 h-4" />
                Simpan Periode, Pejabat &amp; Pengesahan
              </button>
            </div>
          </form>
        </section>
      )}

      {/* Profil Guru Mapel & Identitas Sekolah */}
      {activeSubMenu === 'profile' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden flex flex-col">
          <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
            <Building2 className="w-5 h-5 text-indigo-600 shrink-0" />
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-base font-bold text-slate-900">
                  Profil Guru Mapel &amp; Identitas Sekolah
                </h2>
                <span className="text-xs text-slate-500 truncate max-w-[240px]">
                  · {teacherName || '-'}
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5">
                Identitas pengajar utama dan informasi satuan pendidikan untuk dokumen laporan
              </p>
            </div>
          </div>
          <form onSubmit={handleSaveProfileAccount} className="p-5 space-y-4 flex-1 flex flex-col justify-between">
            <div className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="prof-name" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    Nama Lengkap Guru
                  </label>
                  <input
                    id="prof-name"
                    type="text"
                    value={teacherName}
                    onChange={(e) => setTeacherName(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="prof-nip" className="block text-xs font-semibold text-slate-700 mb-1.5">
                    NIP Guru
                  </label>
                  <input
                    id="prof-nip"
                    type="text"
                    value={teacherNip}
                    onChange={(e) => setTeacherNip(e.target.value)}
                    className="w-full px-3 py-2 text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>

              <div>
                <label htmlFor="prof-school" className="block text-xs font-semibold text-slate-700 mb-1.5">
                  Unit Sekolah
                </label>
                <input
                  id="prof-school"
                  type="text"
                  value={schoolName}
                  onChange={(e) => setSchoolName(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
              </div>

              <div>
                <label htmlFor="prof-email" className="block text-xs font-semibold text-slate-700 mb-1.5">
                  Email Google Pengelola Utama
                </label>
                <input
                  id="prof-email"
                  type="email"
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
              </div>
            </div>

            <div className="pt-2 flex justify-end">
              <button
                type="submit"
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-sm font-semibold transition-colors inline-flex items-center gap-2"
              >
                <Save className="w-4 h-4" />
                Simpan Profil &amp; Akun
              </button>
            </div>
          </form>
        </section>
      )}

      {/* Pengaturan Kop Surat Standar Dinas + Live Preview */}
      {activeSubMenu === 'kop' && (
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
          <FileText className="w-5 h-5 text-indigo-600 shrink-0" />
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-base font-bold text-slate-900">
                Pengaturan Kop Surat Standar Dinas
              </h2>
              <span className="text-xs text-slate-500">
                · {kop.fontFamily || 'Times New Roman'} · Spasi {normalizeKopLineSpacing(kop.lineSpacing).toFixed(2)}x
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Atur 6 baris teks kop surat dan unggah logo instansi kiri/kanan beserta pratinjau langsung bergaris ganda
            </p>
          </div>
        </div>

        <form onSubmit={handleSaveKopSurat} className="p-4 sm:p-5 space-y-6">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
            <div className="lg:col-span-7 space-y-3">
              {/* Pengaturan Jenis Huruf & Perataan Global */}
              <div className="flex flex-wrap items-center justify-between gap-3 p-3 rounded-xl border border-slate-200 bg-slate-50/80">
                <div className="flex items-center gap-2 w-full sm:w-auto">
                  <Type className="w-4 h-4 text-indigo-600 shrink-0" />
                  <label htmlFor="kop-font-family" className="text-xs font-semibold text-slate-700 whitespace-nowrap">
                    Font Kop Surat:
                  </label>
                  <select
                    id="kop-font-family"
                    value={kop.fontFamily || ''}
                    onChange={(e) =>
                      setKop((prev) => ({
                        ...prev,
                        fontFamily: e.target.value as PrintFontFamily,
                      }))
                    }
                    className="flex-1 sm:flex-none px-2.5 py-1.5 text-xs font-medium border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Jenis Huruf--</option>
                    <option value="Times New Roman">Times New Roman</option>
                    <option value="Tahoma">Tahoma</option>
                    <option value="Arial">Arial</option>
                    <option value="Verdana">Verdana</option>
                    <option value="Calibri">Calibri</option>
                    <option value="Georgia">Georgia</option>
                  </select>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-[11px] font-semibold text-slate-500">Semua Baris:</span>
                  <div className="inline-flex rounded-lg border border-slate-200 bg-white overflow-hidden">
                    {(
                      [
                        { align: 'left' as KopTextAlign, label: 'Rata Kiri (Left)', Icon: AlignLeft },
                        { align: 'center' as KopTextAlign, label: 'Rata Tengah (Center)', Icon: AlignCenter },
                        { align: 'right' as KopTextAlign, label: 'Rata Kanan (Right)', Icon: AlignRight },
                        { align: 'justify' as KopTextAlign, label: 'Rata Kanan-Kiri (Justify)', Icon: AlignJustify },
                      ]
                    ).map(({ align, label, Icon }) => {
                      const allMatch = KOP_LINE_KEYS.every(
                        (k) => resolveKopLineStyle(kop, k).align === align
                      );
                      return (
                        <button
                          key={align}
                          type="button"
                          onClick={() => applyKopAlignAll(align)}
                          title={label}
                          aria-label={label}
                          className={`p-2 sm:p-1.5 min-w-[36px] min-h-[36px] sm:min-w-0 sm:min-h-0 flex items-center justify-center transition-colors ${
                            allMatch
                              ? 'bg-indigo-600 text-white'
                              : 'text-slate-600 hover:bg-slate-100'
                          }`}
                        >
                          <Icon className="w-3.5 h-3.5" />
                        </button>
                      );
                    })}
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setKop((prev) => ({
                        ...prev,
                        fontFamily: 'Times New Roman',
                        lineSpacing: DEFAULT_KOP_LINE_SPACING,
                        lineStyles: { ...DEFAULT_KOP_LINE_STYLES },
                      }));
                      onToast('info', 'Gaya, ukuran huruf & spasi baris kop surat direset ke standar.');
                    }}
                    className="px-2.5 py-1.5 min-h-[36px] sm:min-h-0 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-[11px] font-semibold text-slate-600 inline-flex items-center gap-1"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Reset Font
                  </button>
                </div>

                {/* Pengaturan Jarak Antar Baris / Spasi Kop Surat */}
                <div className="w-full pt-2.5 mt-0.5 border-t border-slate-200/80 flex flex-wrap items-center justify-between gap-3">
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-semibold text-slate-700 whitespace-nowrap">
                      Jarak Antar Baris (Spasi):
                    </span>
                    <span className="px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-[11px] font-mono-tabular font-semibold text-indigo-700">
                      {normalizeKopLineSpacing(kop.lineSpacing).toFixed(2)}x
                    </span>
                  </div>
                  <div className="flex items-center gap-2 w-full sm:w-auto sm:flex-1 sm:min-w-[210px] max-w-sm">
                    <button
                      type="button"
                      onClick={() =>
                        setKop((prev) => ({
                          ...prev,
                          lineSpacing: normalizeKopLineSpacing(
                            normalizeKopLineSpacing(prev.lineSpacing) - 0.05
                          ),
                        }))
                      }
                      aria-label="Rapatkan spasi baris kop surat"
                      className="w-9 h-9 sm:w-6 sm:h-6 rounded border border-slate-200 bg-white hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                    >
                      -
                    </button>
                    <input
                      type="range"
                      min={0.85}
                      max={2.4}
                      step={0.05}
                      value={normalizeKopLineSpacing(kop.lineSpacing)}
                      onChange={(e) =>
                        setKop((prev) => ({
                          ...prev,
                          lineSpacing: normalizeKopLineSpacing(e.target.value),
                        }))
                      }
                      aria-label="Slider jarak antar baris kop surat"
                      className="flex-1 min-w-0 accent-indigo-600"
                    />
                    <button
                      type="button"
                      onClick={() =>
                        setKop((prev) => ({
                          ...prev,
                          lineSpacing: normalizeKopLineSpacing(
                            normalizeKopLineSpacing(prev.lineSpacing) + 0.05
                          ),
                        }))
                      }
                      aria-label="Renggangkan spasi baris kop surat"
                      className="w-9 h-9 sm:w-6 sm:h-6 rounded border border-slate-200 bg-white hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                    >
                      +
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setKop((prev) => ({
                          ...prev,
                          lineSpacing: DEFAULT_KOP_LINE_SPACING,
                        }))
                      }
                      className="px-2.5 py-1.5 sm:px-2 sm:py-1 rounded border border-slate-200 bg-white hover:bg-slate-100 text-[11px] font-medium text-slate-600 whitespace-nowrap"
                    >
                      1.25x
                    </button>
                  </div>
                </div>
              </div>

              {[
                { key: 'line1' as const, label: 'Baris 1 (Pemerintah / Yayasan)' },
                { key: 'line2' as const, label: 'Baris 2 (Dinas / Instansi Induk)' },
                { key: 'line3' as const, label: 'Baris 3 (Nama Satuan Pendidikan)' },
                { key: 'line4' as const, label: 'Baris 4 (Alamat Jalan & Kode Pos)' },
                { key: 'line5' as const, label: 'Baris 5 (Telepon & Laman)' },
                { key: 'line6' as const, label: 'Baris 6 (Email & NPSN)' },
              ].map((field) => {
                const style = resolveKopLineStyle(kop, field.key);
                return (
                  <div key={field.key} className="space-y-1.5 p-2.5 rounded-lg border border-slate-200/80 bg-slate-50/40">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <label className="text-xs font-semibold text-slate-700">
                        {field.label}
                      </label>

                      {/* Mini Toolbar: B, I, U, Ukuran Font, Left/Center/Right/Justify */}
                      <div className="flex flex-wrap items-center gap-1.5">
                        <div className="inline-flex rounded-md border border-slate-200 bg-white overflow-hidden">
                          <button
                            type="button"
                            onClick={() => updateKopLineStyle(field.key, { bold: !style.bold })}
                            title="Tebal (Bold)"
                            aria-label={`${field.label} Bold`}
                            className={`px-2 py-1 text-xs font-bold transition-colors ${
                              style.bold
                                ? 'bg-indigo-600 text-white'
                                : 'text-slate-600 hover:bg-slate-100'
                            }`}
                          >
                            <Bold className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => updateKopLineStyle(field.key, { italic: !style.italic })}
                            title="Miring (Italic)"
                            aria-label={`${field.label} Italic`}
                            className={`px-2 py-1 text-xs transition-colors border-l border-slate-200 ${
                              style.italic
                                ? 'bg-indigo-600 text-white'
                                : 'text-slate-600 hover:bg-slate-100'
                            }`}
                          >
                            <Italic className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => updateKopLineStyle(field.key, { underline: !style.underline })}
                            title="Garis Bawah (Underline)"
                            aria-label={`${field.label} Underline`}
                            className={`px-2 py-1 text-xs transition-colors border-l border-slate-200 ${
                              style.underline
                                ? 'bg-indigo-600 text-white'
                                : 'text-slate-600 hover:bg-slate-100'
                            }`}
                          >
                            <Underline className="w-3.5 h-3.5" />
                          </button>
                        </div>

                        <div className="inline-flex items-center rounded-md border border-slate-200 bg-white px-1.5 py-0.5 gap-1">
                          <button
                            type="button"
                            onClick={() =>
                              updateKopLineStyle(field.key, {
                                fontSize: Math.max(7, style.fontSize - 1),
                              })
                            }
                            aria-label={`Perkecil font ${field.label}`}
                            className="w-4 h-5 text-xs font-bold text-slate-600 hover:text-indigo-700"
                          >
                            -
                          </button>
                          <input
                            type="number"
                            min={7}
                            max={28}
                            value={style.fontSize}
                            onChange={(e) => {
                              const n = Number(e.target.value);
                              if (Number.isFinite(n)) {
                                updateKopLineStyle(field.key, {
                                  fontSize: Math.max(7, Math.min(28, Math.round(n))),
                                });
                              }
                            }}
                            aria-label={`Ukuran font ${field.label} (pt)`}
                            className="w-9 text-center text-[11px] font-mono-tabular font-semibold text-slate-800 focus:outline-none"
                          />
                          <span className="text-[10px] text-slate-400">pt</span>
                          <button
                            type="button"
                            onClick={() =>
                              updateKopLineStyle(field.key, {
                                fontSize: Math.min(28, style.fontSize + 1),
                              })
                            }
                            aria-label={`Perbesar font ${field.label}`}
                            className="w-4 h-5 text-xs font-bold text-slate-600 hover:text-indigo-700"
                          >
                            +
                          </button>
                        </div>

                        <div className="inline-flex rounded-md border border-slate-200 bg-white overflow-hidden">
                          {(
                            [
                              { align: 'left' as KopTextAlign, label: 'Left', Icon: AlignLeft },
                              { align: 'center' as KopTextAlign, label: 'Center', Icon: AlignCenter },
                              { align: 'right' as KopTextAlign, label: 'Right', Icon: AlignRight },
                              { align: 'justify' as KopTextAlign, label: 'Justify', Icon: AlignJustify },
                            ]
                          ).map(({ align, label, Icon }, idx) => (
                            <button
                              key={align}
                              type="button"
                              onClick={() => updateKopLineStyle(field.key, { align })}
                              title={`${label} (${field.label})`}
                              aria-label={`${field.label} ${label}`}
                              className={`p-1 transition-colors ${idx > 0 ? 'border-l border-slate-200' : ''} ${
                                style.align === align
                                  ? 'bg-indigo-600 text-white'
                                  : 'text-slate-600 hover:bg-slate-100'
                              }`}
                            >
                              <Icon className="w-3.5 h-3.5" />
                            </button>
                          ))}
                        </div>
                      </div>
                    </div>

                    <input
                      type="text"
                      value={kop[field.key]}
                      onChange={(e) => setKop((prev) => ({ ...prev, [field.key]: e.target.value }))}
                      className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    />
                  </div>
                );
              })}
            </div>

            <div className="lg:col-span-5 space-y-4">
              {/* Upload Logo Kiri & Kanan */}
              <div className="grid grid-cols-1 min-[420px]:grid-cols-2 gap-3">
                <div className="border border-slate-200 rounded-xl p-3 text-center space-y-2.5">
                  <p className="text-xs font-semibold text-slate-700">Logo Kiri</p>
                  <div className="h-24 bg-slate-50 rounded-lg border border-dashed border-slate-300 flex items-center justify-center overflow-hidden p-2">
                    {kop.logoLeft ? (
                      <img src={kop.logoLeft} alt="Logo Kiri" className="max-h-full max-w-full object-contain" />
                    ) : (
                      <span className="text-xs text-slate-400">Kosong</span>
                    )}
                  </div>
                  <div className="flex items-center justify-center gap-1.5">
                    <label className="cursor-pointer px-2.5 py-1.5 rounded-md bg-slate-100 hover:bg-slate-200 text-xs font-medium text-slate-700 inline-flex items-center gap-1">
                      <ImagePlus className="w-3.5 h-3.5" />
                      Unggah
                      <input
                        type="file"
                        accept="image/*"
                        className="hidden"
                        onChange={(e) => handleLogoUpload('logoLeft', e)}
                      />
                    </label>
                    {kop.logoLeft && (
                      <button
                        type="button"
                        onClick={() => {
                          setKop((prev) => ({ ...prev, logoLeft: '' }));
                          onToast('info', 'Logo kiri kop surat dihapus dari pratinjau.');
                        }}
                        className="px-2 py-1.5 rounded-md text-xs text-rose-600 hover:bg-rose-50"
                      >
                        Hapus
                      </button>
                    )}
                  </div>
                  <div className="pt-2 border-t border-slate-100 text-left space-y-1">
                    <div className="flex items-center justify-between text-[11px]">
                      <span className="font-semibold text-slate-600">Ukuran Logo Kiri</span>
                      <span className="font-mono-tabular font-semibold text-indigo-700">
                        {kop.logoLeftSize ?? 72}px
                      </span>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          setKop((prev) => ({
                            ...prev,
                            logoLeftSize: Math.max(28, (prev.logoLeftSize ?? 72) - 4),
                          }))
                        }
                        aria-label="Perkecil Logo Kiri"
                        className="w-6 h-6 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                      >
                        -
                      </button>
                      <input
                        type="range"
                        min={28}
                        max={150}
                        value={kop.logoLeftSize ?? 72}
                        onChange={(e) =>
                          setKop((prev) => ({ ...prev, logoLeftSize: Number(e.target.value) }))
                        }
                        aria-label="Slider ukuran Logo Kiri"
                        className="flex-1 min-w-0 accent-indigo-600"
                      />
                      <button
                        type="button"
                        onClick={() =>
                          setKop((prev) => ({
                            ...prev,
                            logoLeftSize: Math.min(150, (prev.logoLeftSize ?? 72) + 4),
                          }))
                        }
                        aria-label="Perbesar Logo Kiri"
                        className="w-6 h-6 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                      >
                        +
                      </button>
                    </div>
                  </div>
                </div>

                <div className="border border-slate-200 rounded-xl p-3 text-center space-y-2.5">
                  <p className="text-xs font-semibold text-slate-700">Logo Kanan</p>
                  <div className="h-24 bg-slate-50 rounded-lg border border-dashed border-slate-300 flex items-center justify-center overflow-hidden p-2">
                    {kop.logoRight ? (
                      <img src={kop.logoRight} alt="Logo Kanan" className="max-h-full max-w-full object-contain" />
                    ) : (
                      <span className="text-xs text-slate-400">Kosong</span>
                    )}
                  </div>
                  <div className="flex items-center justify-center gap-1.5">
                    <label className="cursor-pointer px-2.5 py-1.5 rounded-md bg-slate-100 hover:bg-slate-200 text-xs font-medium text-slate-700 inline-flex items-center gap-1">
                      <ImagePlus className="w-3.5 h-3.5" />
                      Unggah
                      <input
                        type="file"
                        accept="image/*"
                        className="hidden"
                        onChange={(e) => handleLogoUpload('logoRight', e)}
                      />
                    </label>
                    {kop.logoRight && (
                      <button
                        type="button"
                        onClick={() => {
                          setKop((prev) => ({ ...prev, logoRight: '' }));
                          onToast('info', 'Logo kanan kop surat dihapus dari pratinjau.');
                        }}
                        className="px-2 py-1.5 rounded-md text-xs text-rose-600 hover:bg-rose-50"
                      >
                        Hapus
                      </button>
                    )}
                  </div>
                  <div className="pt-2 border-t border-slate-100 text-left space-y-1">
                    <div className="flex items-center justify-between text-[11px]">
                      <span className="font-semibold text-slate-600">Ukuran Logo Kanan</span>
                      <span className="font-mono-tabular font-semibold text-indigo-700">
                        {kop.logoRightSize ?? 72}px
                      </span>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          setKop((prev) => ({
                            ...prev,
                            logoRightSize: Math.max(28, (prev.logoRightSize ?? 72) - 4),
                          }))
                        }
                        aria-label="Perkecil Logo Kanan"
                        className="w-6 h-6 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                      >
                        -
                      </button>
                      <input
                        type="range"
                        min={28}
                        max={150}
                        value={kop.logoRightSize ?? 72}
                        onChange={(e) =>
                          setKop((prev) => ({ ...prev, logoRightSize: Number(e.target.value) }))
                        }
                        aria-label="Slider ukuran Logo Kanan"
                        className="flex-1 min-w-0 accent-indigo-600"
                      />
                      <button
                        type="button"
                        onClick={() =>
                          setKop((prev) => ({
                            ...prev,
                            logoRightSize: Math.min(150, (prev.logoRightSize ?? 72) + 4),
                          }))
                        }
                        aria-label="Perbesar Logo Kanan"
                        className="w-6 h-6 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 shrink-0"
                      >
                        +
                      </button>
                    </div>
                  </div>
                </div>
              </div>

              <div className="flex flex-col-reverse sm:flex-row sm:items-center justify-between gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => {
                    setKop((prev) => ({ ...prev, logoLeftSize: 72, logoRightSize: 72 }));
                    onToast('info', 'Ukuran logo kop surat dikembalikan ke 72px.');
                  }}
                  className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-3 py-2.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 whitespace-nowrap inline-flex items-center"
                >
                  Reset Ukuran Logo
                </button>
                <button
                  type="submit"
                  className="w-full sm:flex-1 min-h-[44px] sm:min-h-0 app-pressable py-2.5 px-4 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-2"
                >
                  <Save className="w-4 h-4" />
                  Simpan Pengaturan Kop Surat
                </button>
              </div>
            </div>
          </div>

          {/* Live Preview Kop Surat Bergaris Ganda */}
          <div className="border border-slate-200 rounded-xl p-5 bg-slate-50">
            <p className="text-xs font-semibold text-slate-500 mb-3">
              Pratinjau Langsung (Live Preview) Kop Surat Resmi
            </p>
            <div
              className="bg-white p-5 border border-slate-200 text-black overflow-x-auto"
              style={{ fontFamily: getPrintFontCss(kop.fontFamily) }}
            >
              <div style={{ borderBottom: '4px double #000000', paddingBottom: '10px' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                  <tbody>
                    <tr>
                      <td
                        style={{
                          width: `${Math.max(76, (kop.logoLeftSize ?? 72) + 14)}px`,
                          textAlign: 'center',
                          verticalAlign: 'middle',
                          padding: '0 6px',
                          border: 'none',
                        }}
                      >
                        {kop.logoLeft && (
                          <img
                            src={kop.logoLeft}
                            alt="Preview Logo Kiri"
                            style={{
                              width: `${kop.logoLeftSize ?? 72}px`,
                              height: `${kop.logoLeftSize ?? 72}px`,
                              objectFit: 'contain',
                              display: 'inline-block',
                            }}
                          />
                        )}
                      </td>
                      <td
                        style={{
                          fontFamily: getPrintFontCss(kop.fontFamily),
                          verticalAlign: 'middle',
                          lineHeight: `${Math.round(normalizeKopLineSpacing(kop.lineSpacing) * 100)}%`,
                          padding: '0 4px',
                          border: 'none',
                        }}
                      >
                        {KOP_LINE_KEYS.map((key, idx) => {
                          const text = kop[key];
                          if (!text) return null;
                          const s = resolveKopLineStyle(kop, key);
                          return (
                            <p
                              key={key}
                              style={{
                                margin: 0,
                                padding: 0,
                                lineHeight: `${Math.round(normalizeKopLineSpacing(kop.lineSpacing) * 100)}%`,
                                fontSize: `${s.fontSize}pt`,
                                fontWeight: s.bold ? 700 : 400,
                                fontStyle: s.italic ? 'italic' : 'normal',
                                textDecoration: s.underline ? 'underline' : 'none',
                                textAlign: s.align,
                                ...(s.align === 'justify' ? { textAlignLast: 'justify' as const } : {}),
                                ...(idx < 3 ? { textTransform: 'uppercase' as const } : {}),
                                ...(key === 'line4' ? { marginTop: '3px' } : {}),
                              }}
                            >
                              {text}
                            </p>
                          );
                        })}
                      </td>
                      <td
                        style={{
                          width: `${Math.max(76, (kop.logoRightSize ?? 72) + 14)}px`,
                          textAlign: 'center',
                          verticalAlign: 'middle',
                          padding: '0 6px',
                          border: 'none',
                        }}
                      >
                        {kop.logoRight && (
                          <img
                            src={kop.logoRight}
                            alt="Preview Logo Kanan"
                            style={{
                              width: `${kop.logoRightSize ?? 72}px`,
                              height: `${kop.logoRightSize ?? 72}px`,
                              objectFit: 'contain',
                              display: 'inline-block',
                            }}
                          />
                        )}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </form>
      </section>
      )}

      {/* 4 Kartu Master Data */}
      {activeSubMenu === 'master' && (
      <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center gap-2.5">
          <Layers className="w-5 h-5 text-indigo-600 shrink-0" />
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-base font-bold text-slate-900">
                Master Data Referensi
              </h2>
              <span className="text-xs text-slate-500 tabular-nums">
                · {settings.masterClasses.length} kelas · {settings.masterSubjects.length} mapel · {settings.masterExamTypes.length} ujian · {settings.masterAcademicYears.length} TA
              </span>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Kelola daftar kelas, mata pelajaran, jenis ujian, dan tahun ajaran beserta fitur template, impor massal/Excel, dan ekspor
            </p>
          </div>
        </div>
        <div className="p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-indigo-200/80 bg-indigo-50/40 px-4 py-3">
            <div className="min-w-0">
              <p className="text-xs font-bold text-indigo-950">
                Kelas Khusus / Program Pendampingan (mis. TKA, OSN)
              </p>
              <p className="text-[11px] text-indigo-800/80 mt-0.5">
                Ambil siswa dari berbagai kelas reguler secara bebas tanpa menambah atau mengurangi siswa kelas asalnya.
              </p>
            </div>
            <button
              type="button"
              onClick={() => {
                setSpecialModalInitialClass(undefined);
                setSpecialModalOpen(true);
              }}
              className="px-3.5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Layers className="w-3.5 h-3.5" />
              <span>
                Kelola Kelas Khusus (TKA)
                {Object.keys(settings.specialClassMemberships || {}).length > 0
                  ? ` · ${Object.keys(settings.specialClassMemberships || {}).length}`
                  : ''}
              </span>
            </button>
          </div>

        <div className="grid grid-cols-1 md:grid-cols-2 2xl:grid-cols-4 gap-5 items-start">
          <MasterListCard
            title="Master Daftar Kelas"
            subtitle="Klik nama kelas untuk buka detail rombel"
            columnLabel="Nama Kelas"
            samplePlaceholder="XI IPA 2"
            sampleRows={['X-MIPA 1', 'X-MIPA 2', 'XI IPA 1', 'XI IPA 2']}
            exportFilePrefix="Master_Daftar_Kelas"
            items={settings.masterClasses}
            onAdd={(v) => addMasterItem('masterClasses', v)}
            onBatchAdd={(vals, src) => batchAddMasterItems('masterClasses', vals, src)}
            onRename={(i, v) => renameMasterItem('masterClasses', i, v)}
            onDelete={(i) => deleteMasterItem('masterClasses', i)}
            onBatchDelete={(idxs) => batchDeleteMasterItems('masterClasses', idxs)}
            onReorder={(next) => reorderMasterItem('masterClasses', next)}
            onInspectItem={(cls) => setDetailClass(cls)}
            onToast={onToast}
            onConfirm={onConfirm}
          />
          <MasterListCard
            title="Master Mata Pelajaran"
            subtitle="Klik nama mapel untuk buka rekap KBM · Seret atur posisi"
            columnLabel="Mata Pelajaran"
            samplePlaceholder="Matematika Lanjut"
            sampleRows={['Matematika Wajib', 'Matematika Lanjut', 'Fisika', 'Kimia']}
            exportFilePrefix="Master_Mata_Pelajaran"
            items={settings.masterSubjects}
            showAllByDefault={true}
            onAdd={(v) => addMasterItem('masterSubjects', v)}
            onBatchAdd={(vals, src) => batchAddMasterItems('masterSubjects', vals, src)}
            onRename={(i, v) => renameMasterItem('masterSubjects', i, v)}
            onDelete={(i) => deleteMasterItem('masterSubjects', i)}
            onBatchDelete={(idxs) => batchDeleteMasterItems('masterSubjects', idxs)}
            onReorder={(next) => reorderMasterItem('masterSubjects', next)}
            onInspectItem={(subj) => setDetailSubject(subj)}
            onToast={onToast}
            onConfirm={onConfirm}
          />
          <MasterListCard
            title="Master Jenis Ujian"
            subtitle="Kolom penilaian pada Leger Matriks Nilai"
            columnLabel="Jenis Ujian"
            samplePlaceholder="Remedial 1"
            sampleRows={['UH 1', 'UH 2', 'PTS', 'PAS', 'Remedial 1']}
            exportFilePrefix="Master_Jenis_Ujian"
            items={settings.masterExamTypes}
            onAdd={(v) => addMasterItem('masterExamTypes', v)}
            onBatchAdd={(vals, src) => batchAddMasterItems('masterExamTypes', vals, src)}
            onRename={(i, v) => renameMasterItem('masterExamTypes', i, v)}
            onDelete={(i) => deleteMasterItem('masterExamTypes', i)}
            onBatchDelete={(idxs) => batchDeleteMasterItems('masterExamTypes', idxs)}
            onReorder={(next) => reorderMasterItem('masterExamTypes', next)}
            onToast={onToast}
            onConfirm={onConfirm}
          />
          <MasterListCard
            title="Master Tahun Ajaran"
            subtitle="Opsi periode pada halaman login & sistem"
            columnLabel="Tahun Ajaran"
            samplePlaceholder="2027/2028"
            sampleRows={['2025/2026', '2026/2027', '2027/2028']}
            exportFilePrefix="Master_Tahun_Ajaran"
            items={settings.masterAcademicYears}
            activeHighlightItem={settings.academicYear}
            onAdd={(v) => addMasterItem('masterAcademicYears', v)}
            onBatchAdd={(vals, src) => batchAddMasterItems('masterAcademicYears', vals, src)}
            onRename={(i, v) => renameMasterItem('masterAcademicYears', i, v)}
            onDelete={(i) => deleteMasterItem('masterAcademicYears', i)}
            onBatchDelete={(idxs) => batchDeleteMasterItems('masterAcademicYears', idxs)}
            onReorder={(next) => reorderMasterItem('masterAcademicYears', next)}
            onToast={onToast}
            onConfirm={onConfirm}
          />
        </div>
        </div>
      </section>
      )}

      {/* Pengaturan Master Jam Pelajaran Sekolah */}
      {activeSubMenu === 'timetable' && (
      <form onSubmit={handleSaveTimetable} className="space-y-5">
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 sm:px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <Clock className="w-5 h-5 text-indigo-600 shrink-0" />
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  Master Jam Pelajaran Sekolah ({periodSlots.length} JP)
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Atur jam mulai–selesai reguler, jam khusus hari Jumat, dan jam istirahat agar form jadwal, matriks mingguan, serta hasil unduhan otomatis memakai jam resmi sekolah.
                </p>
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={handleResetTimetableDefault}
                className="min-h-[40px] sm:min-h-0 app-pressable px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Reset Standar</span>
              </button>
              <button
                type="submit"
                className="min-h-[40px] sm:min-h-0 app-pressable px-4 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold inline-flex items-center gap-1.5"
              >
                <Save className="w-4 h-4" />
                <span>Simpan Jam Pelajaran</span>
              </button>
            </div>
          </div>

          <div className="p-4 sm:p-5 space-y-5">
            {/* Quick Generator */}
            <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 flex flex-col lg:flex-row lg:items-end justify-between gap-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 flex-1">
                <div>
                  <label htmlFor="tt-quick-start" className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Mulai Jam ke-1 (Generator Otomatis)
                  </label>
                  <input
                    id="tt-quick-start"
                    type="time"
                    value={quickFirstStart}
                    onChange={(e) => setQuickFirstStart(e.target.value)}
                    className="w-full px-3 py-2 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  />
                </div>
                <div>
                  <label htmlFor="tt-quick-dur" className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Durasi per Jam Pelajaran (Menit)
                  </label>
                  <select
                    id="tt-quick-dur"
                    value={quickJpMinutes}
                    onChange={(e) => setQuickJpMinutes(Number(e.target.value))}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value={30}>30 menit / JP</option>
                    <option value={35}>35 menit / JP</option>
                    <option value={40}>40 menit / JP</option>
                    <option value={45}>45 menit / JP (SMA Standar)</option>
                    <option value={50}>50 menit / JP</option>
                  </select>
                </div>
              </div>
              <button
                type="button"
                onClick={handleAutoGeneratePeriodTimes}
                className="w-full lg:w-auto justify-center min-h-[42px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Isi Jam Reguler Otomatis</span>
              </button>
            </div>

            {/* Period Rows */}
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">Daftar Jam Ke- (1 s.d. {periodSlots.length})</h3>
                  <p className="text-[11px] text-slate-500">
                    Kolom Jumat opsional — isi hanya jika durasi/jam hari Jumat berbeda dari Senin–Kamis.
                  </p>
                </div>
                <div className="flex items-center gap-2">
                  {periodSlots.length > 1 && (
                    <button
                      type="button"
                      onClick={() => setPeriodSlots((prev) => prev.slice(0, -1))}
                      className="min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-lg border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-semibold inline-flex items-center gap-1"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>Kurangi JP Terakhir</span>
                    </button>
                  )}
                  {periodSlots.length < 16 && (
                    <button
                      type="button"
                      onClick={() =>
                        setPeriodSlots((prev) => {
                          const nextNum = (prev[prev.length - 1]?.period || 0) + 1;
                          const lastEnd = prev[prev.length - 1]?.endTime || '15:30';
                          const m = lastEnd.match(/^(\d{2}):(\d{2})$/);
                          const startMin = m ? Number(m[1]) * 60 + Number(m[2]) : 15 * 60 + 30;
                          const endMin = Math.min(23 * 60 + 55, startMin + (quickJpMinutes || 45));
                          const fmt = (val: number) =>
                            `${String(Math.floor(val / 60)).padStart(2, '0')}:${String(val % 60).padStart(2, '0')}`;
                          return [
                            ...prev,
                            { period: nextNum, startTime: fmt(startMin), endTime: fmt(endMin) },
                          ];
                        })
                      }
                      className="min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Tambah Jam ke-{periodSlots.length + 1}</span>
                    </button>
                  )}
                </div>
              </div>

              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="hidden md:grid md:grid-cols-12 gap-3 px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-[11px] font-semibold text-slate-600">
                  <div className="col-span-2">Jam Ke-</div>
                  <div className="col-span-2">Mulai (Reguler)</div>
                  <div className="col-span-2">Selesai (Reguler)</div>
                  <div className="col-span-3">Khusus Jumat: Mulai (Opsional)</div>
                  <div className="col-span-3">Khusus Jumat: Selesai (Opsional)</div>
                </div>
                <div className="divide-y divide-slate-100">
                  {periodSlots.map((slot) => (
                    <div
                      key={slot.period}
                      className="p-3 md:px-4 md:py-2.5 grid grid-cols-2 md:grid-cols-12 gap-2.5 items-center bg-white"
                    >
                      <div className="col-span-2 flex items-center justify-between md:justify-start">
                        <span className="text-xs sm:text-sm font-bold text-slate-900 font-mono-tabular">
                          Jam ke-{slot.period}
                        </span>
                        <span className="md:hidden text-[11px] font-mono-tabular text-slate-500">
                          {slot.startTime} - {slot.endTime}
                        </span>
                      </div>

                      <div className="md:col-span-2">
                        <label className="md:hidden block text-[10px] font-semibold text-slate-500 mb-0.5">
                          Mulai Reguler
                        </label>
                        <input
                          type="time"
                          value={slot.startTime}
                          onChange={(e) =>
                            setPeriodSlots((prev) =>
                              prev.map((p) =>
                                p.period === slot.period ? { ...p, startTime: e.target.value } : p
                              )
                            )
                          }
                          aria-label={`Mulai reguler jam ke-${slot.period}`}
                          className="w-full px-2.5 py-1.5 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="md:col-span-2">
                        <label className="md:hidden block text-[10px] font-semibold text-slate-500 mb-0.5">
                          Selesai Reguler
                        </label>
                        <input
                          type="time"
                          value={slot.endTime}
                          onChange={(e) =>
                            setPeriodSlots((prev) =>
                              prev.map((p) =>
                                p.period === slot.period ? { ...p, endTime: e.target.value } : p
                              )
                            )
                          }
                          aria-label={`Selesai reguler jam ke-${slot.period}`}
                          className="w-full px-2.5 py-1.5 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="md:col-span-3">
                        <label className="md:hidden block text-[10px] font-semibold text-slate-500 mb-0.5">
                          Jumat Mulai (Opsional)
                        </label>
                        <input
                          type="time"
                          value={slot.fridayStartTime || ''}
                          onChange={(e) =>
                            setPeriodSlots((prev) =>
                              prev.map((p) =>
                                p.period === slot.period
                                  ? { ...p, fridayStartTime: e.target.value }
                                  : p
                              )
                            )
                          }
                          aria-label={`Mulai Jumat jam ke-${slot.period}`}
                          className="w-full px-2.5 py-1.5 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="md:col-span-3">
                        <label className="md:hidden block text-[10px] font-semibold text-slate-500 mb-0.5">
                          Jumat Selesai (Opsional)
                        </label>
                        <input
                          type="time"
                          value={slot.fridayEndTime || ''}
                          onChange={(e) =>
                            setPeriodSlots((prev) =>
                              prev.map((p) =>
                                p.period === slot.period
                                  ? { ...p, fridayEndTime: e.target.value }
                                  : p
                              )
                            )
                          }
                          aria-label={`Selesai Jumat jam ke-${slot.period}`}
                          className="w-full px-2.5 py-1.5 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>

            {/* Jam Istirahat */}
            <div className="space-y-3 pt-2 border-t border-slate-200">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">
                    Jam Istirahat Sekolah ({breakSlots.length})
                  </h3>
                  <p className="text-[11px] text-slate-500">
                    Ditampilkan sebagai catatan resmi pada pratinjau dan ekspor Matriks Jadwal Mingguan.
                  </p>
                </div>
                {breakSlots.length < 10 && (
                  <button
                    type="button"
                    onClick={() =>
                      setBreakSlots((prev) => [
                        ...prev,
                        {
                          id: `brk-${Date.now()}`,
                          afterPeriod: Math.min(periodSlots.length, Math.max(1, prev.length > 0 ? prev[prev.length - 1].afterPeriod + 2 : 4)),
                          label: `Istirahat ${prev.length + 1}`,
                          timeRange: '10:00 - 10:15',
                          fridayTimeRange: '',
                        },
                      ])
                    }
                    className="min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Tambah Istirahat</span>
                  </button>
                )}
              </div>

              {breakSlots.length === 0 ? (
                <div className="rounded-xl border border-dashed border-slate-200 p-5 text-center text-xs text-slate-500">
                  Belum ada jam istirahat yang dikonfigurasi.
                </div>
              ) : (
                <div className="space-y-2.5">
                  {breakSlots.map((brk) => (
                    <div
                      key={brk.id}
                      className="rounded-xl border border-slate-200 bg-slate-50/50 p-3 grid grid-cols-1 sm:grid-cols-12 gap-2.5 items-end"
                    >
                      <div className="sm:col-span-2">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Setelah JP ke-
                        </label>
                        <select
                          value={brk.afterPeriod}
                          onChange={(e) =>
                            setBreakSlots((prev) =>
                              prev.map((item) =>
                                item.id === brk.id
                                  ? { ...item, afterPeriod: Number(e.target.value) }
                                  : item
                              )
                            )
                          }
                          className="w-full px-2.5 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        >
                          {periodSlots.map((p) => (
                            <option key={p.period} value={p.period}>
                              Jam ke-{p.period}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div className="sm:col-span-4">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Nama / Label Istirahat
                        </label>
                        <input
                          type="text"
                          value={brk.label}
                          onChange={(e) =>
                            setBreakSlots((prev) =>
                              prev.map((item) =>
                                item.id === brk.id ? { ...item, label: e.target.value } : item
                              )
                            )
                          }
                          placeholder="Contoh: Istirahat 1 / Ishoma"
                          className="w-full px-2.5 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="sm:col-span-3">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Waktu Reguler
                        </label>
                        <input
                          type="text"
                          value={brk.timeRange}
                          onChange={(e) =>
                            setBreakSlots((prev) =>
                              prev.map((item) =>
                                item.id === brk.id ? { ...item, timeRange: e.target.value } : item
                              )
                            )
                          }
                          placeholder="10:00 - 10:20"
                          className="w-full px-2.5 py-2 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="sm:col-span-2">
                        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                          Waktu Jumat (Opsional)
                        </label>
                        <input
                          type="text"
                          value={brk.fridayTimeRange || ''}
                          onChange={(e) =>
                            setBreakSlots((prev) =>
                              prev.map((item) =>
                                item.id === brk.id
                                  ? { ...item, fridayTimeRange: e.target.value }
                                  : item
                              )
                            )
                          }
                          placeholder="11:30 - 13:00"
                          className="w-full px-2.5 py-2 text-xs sm:text-sm font-mono-tabular border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        />
                      </div>

                      <div className="sm:col-span-1 flex justify-end">
                        <button
                          type="button"
                          onClick={() =>
                            setBreakSlots((prev) => prev.filter((item) => item.id !== brk.id))
                          }
                          aria-label={`Hapus ${brk.label}`}
                          className="min-h-[38px] sm:min-h-[36px] px-2.5 py-1.5 rounded-lg border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-semibold inline-flex items-center justify-center"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="flex justify-end pt-2 border-t border-slate-100">
              <button
                type="submit"
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-5 py-2.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold inline-flex items-center gap-2"
              >
                <Save className="w-4 h-4" />
                <span>Simpan Master Jam Pelajaran Sekolah</span>
              </button>
            </div>
          </div>
        </section>
      </form>
      )}

      {/* Utilitas Manajemen Data Cloud */}
      {activeSubMenu === 'backup' && (
      <section className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div>
          <h2 className="text-base font-bold text-slate-900">Utilitas Manajemen Data (Cloud Backup & Sinkronisasi)</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Lingkungan Draft dan Deploy terhubung ke database Cloud Firestore yang sama. Gunakan tombol Sinkronkan untuk menyamakan data, pengaturan, dan cache server secara instan, atau ekspor/impor cadangan JSON.
            {lastSyncedAt
              ? ` Terakhir sinkron: ${new Date(lastSyncedAt).toLocaleTimeString('id-ID', {
                  hour: '2-digit',
                  minute: '2-digit',
                  second: '2-digit',
                })}.`
              : ''}
          </p>
        </div>

        <div className="flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center gap-2.5">
          {onSyncNow && (
            <button
              type="button"
              onClick={onSyncNow}
              disabled={syncing}
              className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:opacity-75 disabled:cursor-wait text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0"
            >
              <RefreshCw className={`w-4 h-4 shrink-0 ${syncing ? 'animate-spin' : ''}`} />
              {syncing ? 'Menyinkronkan Database...' : 'Sinkron Cloud Aktif (Draf & Deploy)'}
            </button>
          )}

          <button
            type="button"
            onClick={handleExportJson}
            className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap"
          >
            <Download className="w-4 h-4" />
            Ekspor Backup JSON
          </button>

          <input
            ref={restoreInputRef}
            type="file"
            accept=".json"
            onChange={handleImportJson}
            className="hidden"
            id="restore-json-input"
          />
          <label
            htmlFor="restore-json-input"
            className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable cursor-pointer px-4 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap"
          >
            <Upload className="w-4 h-4" />
            Impor Restore JSON
          </label>

          <button
            type="button"
            onClick={handleResetLocal}
            className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap"
          >
            <RotateCcw className="w-4 h-4" />
            Reset Data Sekolah
          </button>
        </div>
      </section>
      )}

      {/* Kalender Akademik & Hari Efektif Sekolah */}
      {activeSubMenu === 'calendar' && (
        <div className="space-y-6">
          <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-4 sm:px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div className="flex items-center gap-2.5">
                <CalendarDays className="w-5 h-5 text-indigo-600 shrink-0" />
                <div>
                  <h2 className="text-base font-bold text-slate-900">
                    Kalender Akademik &amp; Hari Efektif Sekolah
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Periode TA {calYear} ({calSemester}) · Menentukan tanggal libur, agenda ujian/rapat &amp; perhitungan persentase hari efektif laporan
                  </p>
                </div>
              </div>
              {onImportAcademicEventsBatch && (
                <button
                  type="button"
                  onClick={handleLoadPresetCalendarEvents}
                  className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-3.5 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                >
                  <Plus className="w-4 h-4 shrink-0" />
                  <span>Isi Libur Nasional &amp; PTS/PAS Preset</span>
                </button>
              )}
            </div>

            <div className="p-5 space-y-5">
              {/* Mode Hari Sekolah + Kalkulator Hari Efektif */}
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
                <div className="lg:col-span-4 rounded-xl border border-slate-200 bg-slate-50/70 p-4 space-y-2.5">
                  <p className="text-xs font-bold text-slate-800">
                    Mode Hari Kerja Sekolah
                  </p>
                  <p className="text-[11px] text-slate-500">
                    Menentukan apakah hari Sabtu dihitung sebagai hari efektif KBM atau akhir pekan libur.
                  </p>
                  <div className="grid grid-cols-2 gap-2 pt-1">
                    {(['5-hari', '6-hari'] as EffectiveDayMode[]).map((mode) => {
                      const active = (settings.effectiveDayMode || '5-hari') === mode;
                      return (
                        <button
                          key={mode}
                          type="button"
                          onClick={() => {
                            onUpdateSettings((prev) => ({
                              ...prev,
                              effectiveDayMode: mode,
                            }));
                            onToast(
                              'success',
                              `Mode hari sekolah diubah ke ${
                                mode === '5-hari' ? '5 Hari (Senin–Jumat)' : '6 Hari (Senin–Sabtu)'
                              }.`
                            );
                          }}
                          className={`px-3 py-2 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap ${
                            active
                              ? 'bg-indigo-600 border-indigo-600 text-white shadow-xs'
                              : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                          }`}
                        >
                          {mode === '5-hari' ? '5 Hari (Sen–Jum)' : '6 Hari (Sen–Sab)'}
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className="lg:col-span-8 rounded-xl border border-indigo-200 bg-indigo-50/40 p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <p className="text-xs font-bold text-indigo-950">
                      Ringkasan &amp; Simulasi Hari Efektif Sekolah
                    </p>
                    <div className="flex flex-wrap items-center gap-2 text-xs">
                      <input
                        type="date"
                        value={calRangeStart}
                        onChange={(e) => setCalRangeStart(e.target.value)}
                        aria-label="Tanggal mulai kalkulasi hari efektif"
                        className="px-2.5 py-1 border border-slate-200 rounded-lg bg-white text-xs"
                      />
                      <span className="text-slate-400">s/d</span>
                      <input
                        type="date"
                        value={calRangeEnd}
                        onChange={(e) => setCalRangeEnd(e.target.value)}
                        aria-label="Tanggal selesai kalkulasi hari efektif"
                        className="px-2.5 py-1 border border-slate-200 rounded-lg bg-white text-xs"
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5 tabular-nums">
                    <div className="bg-white rounded-lg border border-slate-200 p-2.5">
                      <p className="text-[11px] text-slate-500">Hari Kerja</p>
                      <p className="text-base font-bold text-slate-900">
                        {calEffectiveSummary.schoolWeekdays} hari
                      </p>
                    </div>
                    <div className="bg-white rounded-lg border border-rose-200 p-2.5">
                      <p className="text-[11px] text-rose-600">Libur Kalender</p>
                      <p className="text-base font-bold text-rose-700">
                        {calEffectiveSummary.holidayWeekdayCount} hari
                      </p>
                    </div>
                    <div className="bg-white rounded-lg border border-emerald-200 p-2.5">
                      <p className="text-[11px] text-emerald-700">Efektif KBM</p>
                      <p className="text-base font-bold text-emerald-700">
                        {calEffectiveSummary.effectiveDays} hari
                      </p>
                    </div>
                    <div className="bg-white rounded-lg border border-indigo-200 p-2.5">
                      <p className="text-[11px] text-indigo-700">Persentase</p>
                      <p className="text-base font-bold text-indigo-700">
                        {calEffectiveSummary.effectivePercent}%
                      </p>
                    </div>
                    <div className="bg-white rounded-lg border border-amber-200 p-2.5">
                      <p className="text-[11px] text-amber-700">Ujian / Rapat</p>
                      <p className="text-base font-bold text-amber-800">
                        {calEffectiveSummary.examDaysCount} / {calEffectiveSummary.meetingDaysCount} hr
                      </p>
                    </div>
                  </div>
                </div>
              </div>

              {/* Form Tambah / Edit Agenda Kalender */}
              <form
                onSubmit={handleSaveCalendarEvent}
                className="rounded-xl border border-slate-200 bg-slate-50/60 p-4 space-y-3"
              >
                <div className="flex items-center justify-between gap-2">
                  <h3 className="text-xs sm:text-sm font-bold text-slate-900">
                    {calEditingId ? 'Edit Agenda Kalender' : '+ Tambah Agenda / Hari Libur Kalender'}
                  </h3>
                  {calEditingId && (
                    <button
                      type="button"
                      onClick={resetCalForm}
                      className="text-xs font-semibold text-slate-500 hover:text-slate-700 inline-flex items-center gap-1"
                    >
                      <X className="w-3.5 h-3.5" />
                      Batal Edit
                    </button>
                  )}
                </div>

                <div className="grid grid-cols-1 md:grid-cols-12 gap-3">
                  <div className="md:col-span-4">
                    <label htmlFor="cal-title" className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Judul Libur / Agenda
                    </label>
                    <input
                      id="cal-title"
                      type="text"
                      value={calForm.title}
                      onChange={(e) => setCalForm((f) => ({ ...f, title: e.target.value }))}
                      placeholder="Contoh: Libur Hari Raya / PTS Ganjil / Rapat Pleno"
                      className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label htmlFor="cal-cat" className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Kategori
                    </label>
                    <select
                      id="cal-cat"
                      value={calForm.category}
                      onChange={(e) => {
                        const cat = e.target.value as AcademicCalendarCategory;
                        setCalForm((f) => ({
                          ...f,
                          category: cat,
                          isHoliday: ACADEMIC_EVENT_CATEGORY_META[cat].defaultIsHoliday,
                        }));
                      }}
                      className="w-full px-2.5 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    >
                      {(Object.keys(ACADEMIC_EVENT_CATEGORY_META) as AcademicCalendarCategory[]).map(
                        (cat) => (
                          <option key={cat} value={cat}>
                            {ACADEMIC_EVENT_CATEGORY_META[cat].label}
                          </option>
                        )
                      )}
                    </select>
                  </div>
                  <div className="md:col-span-2">
                    <label htmlFor="cal-start" className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Tanggal Mulai
                    </label>
                    <input
                      id="cal-start"
                      type="date"
                      value={calForm.startDate}
                      onChange={(e) =>
                        setCalForm((f) => ({
                          ...f,
                          startDate: e.target.value,
                          endDate: !f.endDate || f.endDate < e.target.value ? e.target.value : f.endDate,
                        }))
                      }
                      className="w-full px-2.5 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label htmlFor="cal-end" className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Tanggal Selesai
                    </label>
                    <input
                      id="cal-end"
                      type="date"
                      value={calForm.endDate}
                      min={calForm.startDate}
                      onChange={(e) => setCalForm((f) => ({ ...f, endDate: e.target.value }))}
                      className="w-full px-2.5 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                    />
                  </div>
                  <div className="md:col-span-2 flex items-end">
                    <label className="w-full px-3 py-2 rounded-lg border border-slate-200 bg-white text-xs font-semibold text-slate-700 inline-flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={calForm.isHoliday}
                        onChange={(e) => setCalForm((f) => ({ ...f, isHoliday: e.target.checked }))}
                        className="rounded border-slate-300 text-rose-600 focus:ring-rose-500"
                      />
                      <span>Hari Libur KBM</span>
                    </label>
                  </div>
                </div>

                <div className="flex flex-col sm:flex-row sm:items-center gap-3">
                  <input
                    type="text"
                    value={calForm.description}
                    onChange={(e) => setCalForm((f) => ({ ...f, description: e.target.value }))}
                    placeholder="Keterangan singkat (opsional)..."
                    aria-label="Keterangan agenda kalender"
                    className="flex-1 px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  />
                  <button
                    type="submit"
                    className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs sm:text-sm font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                  >
                    <Save className="w-4 h-4" />
                    <span>{calEditingId ? 'Simpan Perubahan' : 'Simpan Agenda'}</span>
                  </button>
                </div>
              </form>

              {/* Filter & Daftar Agenda Kalender */}
              <div className="space-y-3">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex flex-nowrap sm:flex-wrap items-center gap-1.5 overflow-x-auto no-scrollbar w-full">
                    <button
                      type="button"
                      onClick={() => setCalCategoryFilter('ALL')}
                      className={`px-3 py-1.5 min-h-[40px] sm:min-h-0 app-pressable shrink-0 rounded-lg text-xs font-semibold border transition-colors whitespace-nowrap ${
                        calCategoryFilter === 'ALL'
                          ? 'bg-slate-900 border-slate-900 text-white'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      Semua ({periodCalendarEvents.length})
                    </button>
                    {(Object.keys(ACADEMIC_EVENT_CATEGORY_META) as AcademicCalendarCategory[]).map(
                      (cat) => {
                        const count = periodCalendarEvents.filter((e) => e.category === cat).length;
                        return (
                          <button
                            key={cat}
                            type="button"
                            onClick={() => setCalCategoryFilter(cat)}
                            className={`px-3 py-1.5 min-h-[40px] sm:min-h-0 app-pressable shrink-0 rounded-lg text-xs font-semibold border transition-colors whitespace-nowrap ${
                              calCategoryFilter === cat
                                ? 'bg-indigo-600 border-indigo-600 text-white'
                                : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            {ACADEMIC_EVENT_CATEGORY_META[cat].label} ({count})
                          </button>
                        );
                      }
                    )}
                  </div>
                </div>

                {filteredCalendarEvents.length === 0 ? (
                  <div className="rounded-xl border border-dashed border-slate-200 p-8 text-center text-xs sm:text-sm text-slate-500">
                    Belum ada agenda kalender pada kategori &amp; periode ini. Gunakan tombol preset atau formulir di atas untuk menambahkan.
                  </div>
                ) : (
                  <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 overflow-hidden">
                    {filteredCalendarEvents.map((ev) => {
                      const meta = ACADEMIC_EVENT_CATEGORY_META[ev.category];
                      const dateText =
                        ev.endDate && ev.endDate !== ev.startDate
                          ? `${formatShortDateId(ev.startDate)} – ${formatShortDateId(ev.endDate)}`
                          : formatShortDateId(ev.startDate);
                      return (
                        <div
                          key={ev.id}
                          className="px-4 py-3 bg-white hover:bg-slate-50/70 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5"
                        >
                          <div className="min-w-0 space-y-1">
                            <div className="flex flex-wrap items-center gap-2">
                              <span
                                className={`px-2 py-0.5 rounded text-[11px] font-semibold border ${meta.badgeClass}`}
                              >
                                {meta.label}
                              </span>
                              {ev.isHoliday && (
                                <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-rose-100 text-rose-700 border border-rose-200">
                                  Libur KBM
                                </span>
                              )}
                              <span className="text-xs font-bold text-slate-900">{ev.title}</span>
                            </div>
                            <p className="text-xs text-slate-500 tabular-nums">
                              {dateText}
                              {ev.description ? ` · ${ev.description}` : ''}
                            </p>
                          </div>

                          <div className="flex items-center gap-1.5 shrink-0">
                            <button
                              type="button"
                              onClick={() => {
                                setCalEditingId(ev.id);
                                setCalForm({
                                  title: ev.title,
                                  startDate: ev.startDate,
                                  endDate: ev.endDate || ev.startDate,
                                  category: ev.category,
                                  isHoliday: ev.isHoliday,
                                  description: ev.description || '',
                                });
                              }}
                              className="min-h-[40px] sm:min-h-0 app-pressable px-3 sm:px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-indigo-50 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                              Edit
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteCalendarEvent(ev)}
                              className="min-h-[40px] sm:min-h-0 app-pressable px-3 sm:px-2.5 py-1.5 rounded-lg border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-semibold inline-flex items-center gap-1 whitespace-nowrap"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              Hapus
                            </button>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>
          </section>
        </div>
      )}

      {/* Riwayat Aktivitas (Audit Log) & Keamanan */}
      {activeSubMenu === 'audit' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 sm:px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <ShieldCheck className="w-5 h-5 text-indigo-600 shrink-0" />
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  Riwayat Aktivitas (Audit Log) &amp; Keamanan
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Rekam jejak otomatis perubahan nilai, jurnal, jadwal, siswa, kalender &amp; pengaturan (append-only di server)
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={handleExportAuditLogsXlsx}
              className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="w-4 h-4 shrink-0" />
              <span>Ekspor Excel (.xlsx)</span>
            </button>
          </div>

          <div className="p-4 sm:p-5 space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-12 gap-3">
              <div className="md:col-span-6 relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={auditSearch}
                  onChange={(e) => setAuditSearch(e.target.value)}
                  placeholder="Cari nama guru/admin, email, atau ringkasan perubahan..."
                  aria-label="Cari audit log"
                  className="w-full pl-9 pr-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
              <div className="md:col-span-3">
                <select
                  value={auditEntityFilter}
                  onChange={(e) => setAuditEntityFilter(e.target.value as 'ALL' | AuditLogEntity)}
                  aria-label="Filter entitas audit log"
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="ALL">Semua Modul Data</option>
                  <option value="grade">Nilai Siswa</option>
                  <option value="journal">Jurnal &amp; Presensi</option>
                  <option value="schedule">Jadwal Mengajar</option>
                  <option value="student">Data Siswa</option>
                  <option value="teacher">Data Guru</option>
                  <option value="calendar">Kalender Akademik</option>
                  <option value="account">Akun Pengguna</option>
                  <option value="settings">Pengaturan Sistem</option>
                  <option value="period">Periode Akademik</option>
                  <option value="database">Database &amp; Backup</option>
                </select>
              </div>
              <div className="md:col-span-3">
                <select
                  value={auditActionFilter}
                  onChange={(e) => setAuditActionFilter(e.target.value as 'ALL' | AuditLogAction)}
                  aria-label="Filter jenis aksi audit log"
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  <option value="ALL">Semua Jenis Aksi</option>
                  <option value="create">Tambah (Create)</option>
                  <option value="update">Ubah (Update)</option>
                  <option value="delete">Hapus (Delete)</option>
                  <option value="import">Impor Massal</option>
                  <option value="sync">Sinkronisasi</option>
                  <option value="period_transfer">Tarik Periode</option>
                  <option value="restore">Restore Backup</option>
                  <option value="reset">Reset Data</option>
                </select>
              </div>
            </div>

            {/* Mobile Audit Log Cards */}
            <div className="md:hidden divide-y divide-slate-200 rounded-xl border border-slate-200 overflow-hidden bg-white">
              {filteredAuditLogs.length === 0 ? (
                <div className="py-10 px-4 text-center text-xs sm:text-sm text-slate-500">
                  Belum ada catatan aktivitas yang cocok dengan filter pencarian.
                </div>
              ) : (
                filteredAuditLogs.map((log) => {
                  const actionBadge: Record<AuditLogAction, { label: string; cls: string }> = {
                    create: { label: 'Tambah', cls: 'bg-emerald-50 text-emerald-700 border-emerald-200' },
                    update: { label: 'Ubah', cls: 'bg-indigo-50 text-indigo-700 border-indigo-200' },
                    delete: { label: 'Hapus', cls: 'bg-rose-50 text-rose-700 border-rose-200' },
                    import: { label: 'Impor', cls: 'bg-sky-50 text-sky-700 border-sky-200' },
                    sync: { label: 'Sinkron', cls: 'bg-teal-50 text-teal-700 border-teal-200' },
                    period_transfer: { label: 'Tarik Data', cls: 'bg-violet-50 text-violet-700 border-violet-200' },
                    restore: { label: 'Restore', cls: 'bg-amber-50 text-amber-800 border-amber-200' },
                    reset: { label: 'Reset', cls: 'bg-rose-100 text-rose-800 border-rose-300' },
                  };
                  const entityLabels: Record<AuditLogEntity, string> = {
                    journal: 'Jurnal',
                    schedule: 'Jadwal',
                    grade: 'Nilai',
                    student: 'Siswa',
                    teacher: 'Guru',
                    account: 'Akun',
                    settings: 'Pengaturan',
                    calendar: 'Kalender',
                    period: 'Periode',
                    database: 'Database',
                  };
                  const meta = actionBadge[log.action] || actionBadge.update;
                  return (
                    <div key={`mob-log-${log.id}`} className="p-3.5 space-y-1.5">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex items-center gap-1.5">
                          <span className={`inline-flex px-2 py-0.5 rounded text-[11px] font-semibold border ${meta.cls}`}>
                            {meta.label}
                          </span>
                          <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-semibold">
                            {entityLabels[log.entityType] || log.entityType}
                          </span>
                        </div>
                        <span className="text-[11px] text-slate-500 tabular-nums">
                          {new Date(log.timestamp).toLocaleString('id-ID', {
                            dateStyle: 'short',
                            timeStyle: 'short',
                          })}
                        </span>
                      </div>
                      <p className="text-xs text-slate-800 leading-relaxed">{log.summary}</p>
                      <div className="flex flex-wrap items-center justify-between gap-1 text-[11px] text-slate-500 pt-1">
                        <span className="font-semibold text-slate-700">
                          {log.actorName} ({log.actorRole})
                        </span>
                        {log.academicYear && (
                          <span>
                            TA {log.academicYear} ({log.semester})
                          </span>
                        )}
                      </div>
                    </div>
                  );
                })
              )}
            </div>

            {/* Desktop Audit Log Table */}
            <div className="hidden md:block overflow-x-auto table-scroll rounded-xl border border-slate-200">
              <table className="w-full text-left border-collapse text-xs sm:text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-600 text-[11px] uppercase tracking-wider">
                    <th className="py-2.5 px-3 whitespace-nowrap">Waktu</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Pelaku</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Aksi</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">Modul</th>
                    <th className="py-2.5 px-3">Ringkasan Aktivitas</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 bg-white">
                  {filteredAuditLogs.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="py-10 text-center text-xs sm:text-sm text-slate-500">
                        Belum ada catatan aktivitas yang cocok dengan filter pencarian.
                      </td>
                    </tr>
                  ) : (
                    filteredAuditLogs.map((log) => {
                      const actionBadge: Record<AuditLogAction, { label: string; cls: string }> = {
                        create: { label: 'Tambah', cls: 'bg-emerald-50 text-emerald-700 border-emerald-200' },
                        update: { label: 'Ubah', cls: 'bg-indigo-50 text-indigo-700 border-indigo-200' },
                        delete: { label: 'Hapus', cls: 'bg-rose-50 text-rose-700 border-rose-200' },
                        import: { label: 'Impor', cls: 'bg-sky-50 text-sky-700 border-sky-200' },
                        sync: { label: 'Sinkron', cls: 'bg-teal-50 text-teal-700 border-teal-200' },
                        period_transfer: { label: 'Tarik Data', cls: 'bg-violet-50 text-violet-700 border-violet-200' },
                        restore: { label: 'Restore', cls: 'bg-amber-50 text-amber-800 border-amber-200' },
                        reset: { label: 'Reset', cls: 'bg-rose-100 text-rose-800 border-rose-300' },
                      };
                      const entityLabels: Record<AuditLogEntity, string> = {
                        journal: 'Jurnal',
                        schedule: 'Jadwal',
                        grade: 'Nilai',
                        student: 'Siswa',
                        teacher: 'Guru',
                        account: 'Akun',
                        settings: 'Pengaturan',
                        calendar: 'Kalender',
                        period: 'Periode',
                        database: 'Database',
                      };
                      const meta = actionBadge[log.action] || actionBadge.update;
                      return (
                        <tr key={log.id} className="hover:bg-slate-50/70 align-top">
                          <td className="py-2.5 px-3 whitespace-nowrap text-xs text-slate-600 tabular-nums">
                            {new Date(log.timestamp).toLocaleString('id-ID', {
                              dateStyle: 'short',
                              timeStyle: 'medium',
                            })}
                          </td>
                          <td className="py-2.5 px-3 whitespace-nowrap">
                            <p className="text-xs font-semibold text-slate-900">{log.actorName}</p>
                            <p className="text-[11px] text-slate-500">
                              {log.actorRole} · {log.actorEmail}
                            </p>
                          </td>
                          <td className="py-2.5 px-3 whitespace-nowrap">
                            <span
                              className={`inline-flex px-2 py-0.5 rounded text-[11px] font-semibold border ${meta.cls}`}
                            >
                              {meta.label}
                            </span>
                          </td>
                          <td className="py-2.5 px-3 whitespace-nowrap text-xs font-medium text-slate-700">
                            {entityLabels[log.entityType] || log.entityType}
                          </td>
                          <td className="py-2.5 px-3 text-xs text-slate-800 leading-relaxed">
                            <p>{log.summary}</p>
                            {log.academicYear && (
                              <span className="text-[11px] text-slate-400">
                                TA {log.academicYear} ({log.semester})
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </section>
      )}

      <SignaturePadModal
        open={sigModalOpen}
        title="Tanda Tangan Digital Kepala Sekolah"
        initialImage={principalSignatureImage}
        onClose={() => setSigModalOpen(false)}
        onSave={(dataUrl) => {
          setPrincipalSignatureImage(dataUrl);
          onToast(
            dataUrl ? 'success' : 'info',
            dataUrl
              ? 'TTD Kepala Sekolah disimpan ke pratinjau. Klik Simpan untuk menerapkan.'
              : 'TTD Kepala Sekolah dikosongkan.'
          );
        }}
      />

      {/* Modal Detail Rombel (Master Daftar Kelas) */}
      {detailClass && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-end sm:items-center justify-center p-0 sm:p-4">
          <div className="bg-white border border-slate-200 rounded-t-3xl sm:rounded-2xl max-w-3xl w-full max-h-[92dvh] flex flex-col shadow-xl overflow-hidden">
            <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
              <div className="min-w-0">
                <h3 className="text-base font-bold text-slate-900 flex flex-wrap items-center gap-2">
                  <span>Detail Rombel: {detailClass}</span>
                  {isSpecialClass(detailClass, settings.specialClassMemberships) && (
                    <span className="px-2 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-800 text-[11px] font-semibold">
                      Kelas Khusus
                    </span>
                  )}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {rombelStudents.length} siswa terdaftar · L:{' '}
                  {rombelStudents.filter((s) => s.gender === 'L').length} · P:{' '}
                  {rombelStudents.filter((s) => s.gender === 'P').length} · Aktif:{' '}
                  {rombelStudents.filter((s) => s.status === 'Aktif').length}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDetailClass(null)}
                className="min-w-[44px] min-h-[44px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-2 sm:p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 app-pressable shrink-0"
                aria-label="Tutup"
              >
                <X className="w-5 h-5 sm:w-4 sm:h-4" />
              </button>
            </div>
            {(() => {
              const assignedClassTeachers = getTeachersAssignedToClass(scopedDb.teachers, detailClass);
              return (
                <div className="px-4 sm:px-5 py-2.5 bg-slate-50/80 border-b border-slate-200 flex flex-wrap items-center gap-1.5 text-xs shrink-0">
                  <span className="font-semibold text-slate-700 mr-1">Guru Pengampu:</span>
                  {assignedClassTeachers.length === 0 ? (
                    <span className="text-slate-400">Belum ada guru pengampu terhubung di Data Guru.</span>
                  ) : (
                    assignedClassTeachers.map(({ teacher, subjects }) => (
                      <span
                        key={teacher.id}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium"
                      >
                        <span className="font-semibold">{teacher.name}</span>
                        <span className="text-indigo-600">({subjects.join(', ')})</span>
                      </span>
                    ))
                  )}
                </div>
              );
            })()}
            <div className="flex-1 min-h-0 overflow-y-auto table-scroll">
              {/* Mobile Student List */}
              <div className="md:hidden divide-y divide-slate-100">
                {rombelStudents.length === 0 ? (
                  <div className="px-4 py-8 text-center text-xs text-slate-400">
                    Belum ada siswa yang terdaftar pada rombel {detailClass}. Jika ini kelas khusus (seperti TKA), klik &ldquo;Atur Anggota Kelas Khusus&rdquo; di bawah untuk memilih siswa dari kelas reguler.
                  </div>
                ) : (
                  rombelStudents.map((st, idx) => (
                    <div key={`mob-cls-st-${st.id}`} className="px-4 py-3 space-y-1">
                      <div className="flex items-start justify-between gap-2">
                        <button
                          type="button"
                          onClick={() => setDetailStudent(st)}
                          className="text-left text-sm font-semibold text-indigo-700 hover:underline min-h-[36px] flex items-center"
                        >
                          <span className="text-slate-400 font-mono-tabular mr-1.5">
                            {st.absentNo || idx + 1}.
                          </span>
                          <span>{st.name}</span>
                        </button>
                        <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-semibold shrink-0">
                          {st.gender} · {st.status}
                        </span>
                      </div>
                      <div className="flex flex-wrap items-center justify-between gap-1 text-[11px] text-slate-500">
                        <span className="font-mono-tabular">
                          NIS {st.nis}
                          {st.nisn ? ` / ${st.nisn}` : ''}
                        </span>
                        <span>Wali: {st.homeroomTeacher || '-'}</span>
                      </div>
                      {st.className !== detailClass && (
                        <span className="inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                          Asal: {st.className}
                        </span>
                      )}
                    </div>
                  ))
                )}
              </div>

              {/* Desktop Student Table */}
              <table className="hidden md:table w-full text-left border-collapse text-xs sm:text-sm">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 z-10">
                  <tr>
                    <th className="px-4 py-2.5 font-semibold text-slate-700 w-14">Absen</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">NIS / NISN</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Nama Siswa</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700 w-12">L/P</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Status</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Wali Kelas</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {rombelStudents.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="px-4 py-8 text-center text-xs text-slate-400">
                        Belum ada siswa yang terdaftar pada rombel {detailClass}. Jika ini kelas khusus (seperti TKA), klik &ldquo;Atur Anggota Kelas Khusus&rdquo; di bawah untuk memilih siswa dari kelas reguler.
                      </td>
                    </tr>
                  ) : (
                    rombelStudents.map((st, idx) => (
                      <tr key={st.id} className="hover:bg-slate-50">
                        <td className="px-4 py-2 font-mono-tabular text-slate-600">
                          {st.absentNo || idx + 1}
                        </td>
                        <td className="px-4 py-2 font-mono-tabular text-slate-600">
                          {st.nis}
                          {st.nisn ? ` / ${st.nisn}` : ''}
                        </td>
                        <td className="px-4 py-2 font-medium text-slate-900">
                          <button
                            type="button"
                            onClick={() => setDetailStudent(st)}
                            title="Klik untuk melihat detail informasi siswa"
                            className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer"
                          >
                            {st.name}
                          </button>
                          {st.className !== detailClass && (
                            <span className="ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                              Asal: {st.className}
                            </span>
                          )}
                        </td>
                        <td className="px-4 py-2 text-slate-700">{st.gender}</td>
                        <td className="px-4 py-2 text-slate-700">{st.status}</td>
                        <td className="px-4 py-2 text-slate-600">{st.homeroomTeacher || '-'}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            <div className="px-4 sm:px-5 py-3 pb-[max(0.75rem,env(safe-area-inset-bottom))] border-t border-slate-200 flex flex-col-reverse sm:flex-row sm:items-center justify-between gap-2 shrink-0 bg-white">
              <button
                type="button"
                onClick={() => {
                  const target = detailClass;
                  setDetailClass(null);
                  setSpecialModalInitialClass(target || undefined);
                  setSpecialModalOpen(true);
                }}
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-3.5 py-2 sm:py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1.5"
              >
                <Layers className="w-3.5 h-3.5" />
                <span>
                  {isSpecialClass(detailClass, settings.specialClassMemberships)
                    ? 'Atur Anggota Kelas Khusus'
                    : 'Jadikan / Kelola Kelas Khusus'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => setDetailClass(null)}
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 sm:py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Rekap KBM (Master Mata Pelajaran) */}
      {detailSubject && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-end sm:items-center justify-center p-0 sm:p-4">
          <div className="bg-white border border-slate-200 rounded-t-3xl sm:rounded-2xl max-w-3xl w-full max-h-[92dvh] flex flex-col shadow-xl overflow-hidden">
            <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
              <div className="min-w-0">
                <h3 className="text-base font-bold text-slate-900 truncate">
                  Rekap KBM: {detailSubject}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {subjectJournals.length} pertemuan tercatat · Periode {db.session.academicYear} ({db.session.semester})
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDetailSubject(null)}
                className="min-w-[44px] min-h-[44px] sm:min-w-0 sm:min-h-0 flex items-center justify-center p-2 sm:p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 app-pressable shrink-0"
                aria-label="Tutup"
              >
                <X className="w-5 h-5 sm:w-4 sm:h-4" />
              </button>
            </div>
            {(() => {
              const assignedSubjectTeachers = getTeachersAssignedToSubject(
                scopedDb.teachers,
                detailSubject
              );
              return (
                <div className="px-4 sm:px-5 py-2.5 bg-slate-50/80 border-b border-slate-200 flex flex-wrap items-center gap-1.5 text-xs shrink-0">
                  <span className="font-semibold text-slate-700 mr-1">Guru Pengampu:</span>
                  {assignedSubjectTeachers.length === 0 ? (
                    <span className="text-slate-400">Belum ada guru pengampu terdaftar pada Data Guru.</span>
                  ) : (
                    assignedSubjectTeachers.map(({ teacher, classes }) => (
                      <span
                        key={teacher.id}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium"
                      >
                        <span className="font-semibold">{teacher.name}</span>
                        {classes.length > 0 && (
                          <span className="text-indigo-600">({classes.join(', ')})</span>
                        )}
                      </span>
                    ))
                  )}
                </div>
              );
            })()}
            <div className="flex-1 min-h-0 overflow-y-auto table-scroll">
              {/* Mobile Subject Journals */}
              <div className="md:hidden divide-y divide-slate-100">
                {subjectJournals.length === 0 ? (
                  <div className="px-4 py-8 text-center text-xs text-slate-400">
                    Belum ada jurnal mengajar untuk mata pelajaran {detailSubject} pada periode aktif.
                  </div>
                ) : (
                  subjectJournals.map((j) => {
                    const vals = Object.values(j.attendance || {});
                    const h = vals.filter((a) => a.status === 'H').length;
                    const s = vals.filter((a) => a.status === 'S').length;
                    const i = vals.filter((a) => a.status === 'I').length;
                    const a = vals.filter((a) => a.status === 'A').length;
                    const d = vals.filter((a) => a.status === 'D').length;
                    return (
                      <div key={`mob-subj-j-${j.id}`} className="px-4 py-3 space-y-1">
                        <div className="flex items-center justify-between gap-2 text-xs">
                          <span className="font-bold text-slate-900">
                            {j.className} · Jam {j.jamKe}
                          </span>
                          <span className="font-mono-tabular text-slate-500">
                            {formatShortDateId(j.date)}
                          </span>
                        </div>
                        <p className="text-xs text-slate-700">{j.topic}</p>
                        <p className="text-[11px] font-mono-tabular text-slate-500">
                          H:{h} · S:{s} · I:{i} · A:{a} · D:{d}
                        </p>
                      </div>
                    );
                  })
                )}
              </div>

              {/* Desktop Subject Journals Table */}
              <table className="hidden md:table w-full text-left border-collapse text-xs sm:text-sm">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 z-10">
                  <tr>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Tanggal</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Jam Ke</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Kelas</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Materi Pokok</th>
                    <th className="px-4 py-2.5 font-semibold text-slate-700">Presensi (H/S/I/A/D)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {subjectJournals.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="px-4 py-8 text-center text-xs text-slate-400">
                        Belum ada jurnal mengajar untuk mata pelajaran {detailSubject} pada periode aktif.
                      </td>
                    </tr>
                  ) : (
                    subjectJournals.map((j) => {
                      const vals = Object.values(j.attendance || {});
                      const h = vals.filter((a) => a.status === 'H').length;
                      const s = vals.filter((a) => a.status === 'S').length;
                      const i = vals.filter((a) => a.status === 'I').length;
                      const a = vals.filter((a) => a.status === 'A').length;
                      const d = vals.filter((a) => a.status === 'D').length;
                      return (
                        <tr key={j.id} className="hover:bg-slate-50">
                          <td className="px-4 py-2 font-mono-tabular text-slate-700 whitespace-nowrap">
                            {formatShortDateId(j.date)}
                          </td>
                          <td className="px-4 py-2 font-mono-tabular text-slate-600">{j.jamKe}</td>
                          <td className="px-4 py-2 font-medium text-slate-900">{j.className}</td>
                          <td className="px-4 py-2 text-slate-700">{j.topic}</td>
                          <td className="px-4 py-2 font-mono-tabular text-slate-600 whitespace-nowrap">
                            {h} / {s} / {i} / {a} / {d}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
            <div className="px-4 sm:px-5 py-3 pb-[max(0.75rem,env(safe-area-inset-bottom))] border-t border-slate-200 flex justify-end shrink-0 bg-white">
              <button
                type="button"
                onClick={() => setDetailSubject(null)}
                className="w-full sm:w-auto justify-center min-h-[44px] sm:min-h-0 app-pressable px-4 py-2 sm:py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      <SpecialClassModal
        open={specialModalOpen}
        onClose={() => {
          setSpecialModalOpen(false);
          setSpecialModalInitialClass(undefined);
        }}
        students={scopedDb.students}
        teachers={scopedDb.teachers}
        settings={settings}
        onUpdateSettings={onUpdateSettings}
        onBatchUpdateTeachers={onBatchUpdateTeachers}
        onToast={onToast}
        initialClassName={specialModalInitialClass}
      />

      <StudentDetailModal
        student={detailStudent}
        db={scopedDb}
        onClose={() => setDetailStudent(null)}
      />

      {onPullDataBetweenPeriods && (
        <PeriodTransferModal
          open={transferModalState.open}
          db={db}
          initialTargetPeriod={transferModalState.targetPeriod}
          onClose={() => setTransferModalState({ open: false, targetPeriod: null })}
          onPullData={onPullDataBetweenPeriods}
          onToast={onToast}
        />
      )}
    </div>
  );
}
