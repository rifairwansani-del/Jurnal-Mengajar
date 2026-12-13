import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  ArrowRight,
  ArrowRightLeft,
  CalendarDays,
  Check,
  ClipboardList,
  Columns3,
  Copy,
  FileSpreadsheet,
  Grid3x3,
  Layers,
  Pencil,
  Plus,
  RotateCcw,
  Save,
  Sparkles,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import {
  GradeEntry,
  GradeMatrixConfig,
  GradeRowMarker,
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
  compareClassNames,
  compareStudentsByClassAndAbsent,
  findTeachersForClassAndSubject,
  formatDailyGradeLabel,
  formatShortDateId,
  getSpecialClassMemberIds,
  getStudentsForClass,
  getTeacherSubjects,
  getTodayISO,
  isDailyGradeExamType,
  isSpecialClass,
  makeDailyGradeExamType,
  makeGradeId,
  parseDailyGradeExamType,
  resolveGradeMatrixColumns,
  resolveSubjectsForClassAndTeacher,
} from '../utils/portalHelpers';
import { ConfirmDialogState } from './FeedbackUI';
import { FormModal } from './FormModal';
import { StudentDetailModal } from './StudentDetailModal';
import { TableExportToolbar } from './TableExportToolbar';
import { resolveUserRoleScope } from '../utils/rolePermissions';

interface GradesViewProps {
  db: PortalDatabase;
  onDirtyChange?: (dirty: boolean) => void;
  onUpsertGradesBatch: (entries: GradeEntry[]) => void;
  onDeleteGradesForStudents: (studentIds: string[], className: string, subject: string) => void;
  onDeleteGradesByIds: (ids: string[]) => void;
  onMoveGradesSubject: (params: {
    sourceSubject: string;
    targetSubject: string;
    classNames: string[];
    examTypes?: string[];
    studentIds?: string[];
    overwriteExisting?: boolean;
    deleteSource?: boolean;
  }) => { movedCount: number; skippedConflict: number; deletedSourceCount: number };
  onUpsertGradeMatrix: (input: {
    id?: string;
    className: string;
    subject: string;
    examTypes: string[];
    academicYear?: string;
    semester?: SemesterType;
    ownerEmail?: string;
    ownerName?: string;
  }) => GradeMatrixConfig | null;
  onDeleteGradeMatrix: (matrixId: string) => void;
  onRenameGradeMatrixColumn: (params: {
    className: string;
    subject: string;
    ownerEmail?: string;
    oldName: string;
    newName: string;
    examTypes: string[];
  }) => boolean;
  onDeleteGradeMatrixColumn: (params: {
    className: string;
    subject: string;
    ownerEmail?: string;
    columnName: string;
    nextExamTypes: string[];
    deleteScores?: boolean;
  }) => boolean;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
  onConfirm: (cfg: Omit<ConfirmDialogState, 'open'>) => void;
}

type GradesSubMenu = 'daily' | 'exam' | 'matrix';

const MARKER_CONFIG: {
  id: GradeRowMarker;
  label: string;
  dotClass: string;
  rowBgClass: string;
}[] = [
  { id: 'neutral', label: 'Netral', dotClass: 'bg-slate-400', rowBgClass: 'bg-white' },
  { id: 'green', label: 'Tuntas', dotClass: 'bg-emerald-500', rowBgClass: 'bg-emerald-50/70' },
  { id: 'yellow', label: 'Remedial', dotClass: 'bg-amber-400', rowBgClass: 'bg-amber-50/70' },
  { id: 'red', label: 'Perhatian', dotClass: 'bg-rose-500', rowBgClass: 'bg-rose-50/70' },
  { id: 'blue', label: 'Pengayaan', dotClass: 'bg-sky-500', rowBgClass: 'bg-sky-50/70' },
];

function sanitizeGradeFilePart(value: string): string {
  return String(value || '')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_|_$/g, '');
}

function splitDelimitedImportLine(line: string, sep: string): string[] {
  if (sep !== ',') {
    return line.split(sep).map((c) => c.trim());
  }
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === ',' && !inQuotes) {
      out.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

function parsePasteTextToMatrix(text: string): string[][] {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  return lines.map((line) => {
    if (line.includes('\t')) return splitDelimitedImportLine(line, '\t');
    if (line.includes(';')) return splitDelimitedImportLine(line, ';');
    return splitDelimitedImportLine(line, ',');
  });
}

function parseNumericScoreCell(raw: unknown): number | null | 'invalid' {
  const str = String(raw ?? '').trim();
  if (str === '' || str === '-' || str === '—') return null;
  const normalized =
    str.includes(',') && !str.includes('.') ? str.replace(',', '.') : str;
  const num = Number(normalized);
  if (Number.isNaN(num)) return 'invalid';
  const clamped = Math.max(0, Math.min(100, num));
  return Math.round(clamped * 100) / 100;
}

function normalizeLookupText(val: unknown): string {
  return String(val ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function findStudentByTokens(
  studentsPool: Student[],
  nisToken: string,
  nisnToken: string,
  nameToken: string,
  fallbackCells: string[]
): Student | undefined {
  const matchByNis = (tok: string): Student | undefined => {
    const clean = tok.trim().toLowerCase();
    if (!clean) return undefined;
    const exact = studentsPool.find((s) => s.nis.trim().toLowerCase() === clean);
    if (exact) return exact;
    const stripped = clean.replace(/^0+/, '');
    if (stripped) {
      return studentsPool.find(
        (s) => s.nis.trim().toLowerCase().replace(/^0+/, '') === stripped
      );
    }
    return undefined;
  };

  const matchByNisn = (tok: string): Student | undefined => {
    const clean = tok.trim().toLowerCase();
    if (!clean || clean === '-') return undefined;
    return studentsPool.find(
      (s) => (s.nisn || '').trim().toLowerCase() === clean
    );
  };

  const matchByName = (tok: string): Student | undefined => {
    const clean = normalizeLookupText(tok);
    if (!clean || clean === '-') return undefined;
    return studentsPool.find((s) => normalizeLookupText(s.name) === clean);
  };

  if (nisToken) {
    const found = matchByNis(nisToken);
    if (found) return found;
  }
  if (nisnToken) {
    const found = matchByNisn(nisnToken);
    if (found) return found;
  }
  if (nameToken) {
    const found = matchByName(nameToken);
    if (found) return found;
  }

  for (let i = 0; i < Math.min(4, fallbackCells.length); i += 1) {
    const cell = fallbackCells[i];
    if (!cell) continue;
    const found = matchByNis(cell) || matchByNisn(cell) || matchByName(cell);
    if (found) return found;
  }
  return undefined;
}

function parseSingleScoreImportRows(
  rawRows: unknown[][],
  studentsPool: Student[]
): {
  items: { student: Student; score: number; note: string }[];
  skippedInvalid: number;
} {
  let headerRowIdx = -1;
  let nisIdx = -1;
  let nisnIdx = -1;
  let nameIdx = -1;
  let scoreIdx = -1;
  let noteIdx = -1;

  const maxHeaderScan = Math.min(6, rawRows.length);
  for (let r = 0; r < maxHeaderScan; r += 1) {
    const row = (rawRows[r] || []).map((c) => normalizeLookupText(c));
    const hasStudentCol = row.some(
      (c) => c === 'nis' || c === 'nisn' || c.includes('nama')
    );
    const hasScoreCol = row.some(
      (c) =>
        (c.includes('nilai') || c.includes('skor') || c === 'score') &&
        !c.includes('status')
    );
    if (hasStudentCol || hasScoreCol) {
      headerRowIdx = r;
      row.forEach((cell, cIdx) => {
        if (nisIdx < 0 && cell === 'nis') nisIdx = cIdx;
        else if (nisnIdx < 0 && cell === 'nisn') nisnIdx = cIdx;
        else if (nameIdx < 0 && cell.includes('nama')) nameIdx = cIdx;
        else if (
          scoreIdx < 0 &&
          (cell.includes('nilai') || cell.includes('skor') || cell === 'score') &&
          !cell.includes('status')
        ) {
          scoreIdx = cIdx;
        } else if (
          noteIdx < 0 &&
          (cell.includes('catatan') || cell.includes('keterangan') || cell === 'ket' || cell === 'note')
        ) {
          noteIdx = cIdx;
        }
      });
      break;
    }
  }

  const items: { student: Student; score: number; note: string }[] = [];
  let skippedInvalid = 0;
  const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

  for (let r = startRow; r < rawRows.length; r += 1) {
    const cols = (rawRows[r] || []).map((c) => String(c ?? '').trim());
    if (cols.every((c) => c === '')) continue;

    if (headerRowIdx >= 0) {
      const student = findStudentByTokens(
        studentsPool,
        nisIdx >= 0 ? cols[nisIdx] ?? '' : '',
        nisnIdx >= 0 ? cols[nisnIdx] ?? '' : '',
        nameIdx >= 0 ? cols[nameIdx] ?? '' : '',
        cols
      );
      if (!student) continue;

      let rawScore = scoreIdx >= 0 ? cols[scoreIdx] ?? '' : '';
      if (scoreIdx < 0) {
        const candidate = cols.find(
          (c, idx) =>
            idx !== nisIdx &&
            idx !== nisnIdx &&
            idx !== nameIdx &&
            idx !== noteIdx &&
            parseNumericScoreCell(c) !== 'invalid' &&
            c !== ''
        );
        rawScore = candidate ?? '';
      }

      const parsedScore = parseNumericScoreCell(rawScore);
      if (parsedScore === 'invalid') {
        skippedInvalid += 1;
        continue;
      }
      if (parsedScore === null) continue;

      const note = noteIdx >= 0 ? cols[noteIdx] ?? '' : '';
      items.push({ student, score: parsedScore, note });
      continue;
    }

    // Positional fallback without header row
    if (cols.length < 2) continue;
    const c0 = cols[0] ?? '';
    const c1 = cols[1] ?? '';
    const firstMatchedIdx = (() => {
      const s0 = findStudentByTokens(studentsPool, c0, c0, c0, []);
      if (s0) return 0;
      const s1 = findStudentByTokens(studentsPool, c1, c1, c1, []);
      if (s1) return 1;
      return -1;
    })();
    if (firstMatchedIdx < 0) continue;

    const student = findStudentByTokens(
      studentsPool,
      cols[firstMatchedIdx] ?? '',
      cols[firstMatchedIdx] ?? '',
      cols[firstMatchedIdx] ?? '',
      cols
    );
    if (!student) continue;

    let foundScore: number | null = null;
    let foundNote = '';
    for (let c = firstMatchedIdx + 1; c < cols.length; c += 1) {
      const cell = cols[c];
      if (!cell || cell === '-') continue;
      const lower = cell.toLowerCase();
      if (
        c === firstMatchedIdx + 1 &&
        (normalizeLookupText(cell) === normalizeLookupText(student.name) ||
          lower === student.nis.toLowerCase() ||
          (student.nisn && lower === student.nisn.toLowerCase()))
      ) {
        continue;
      }
      if (lower === 'tuntas' || lower === 'remedial' || lower === 'belum diisi') {
        continue;
      }
      if (foundScore === null) {
        const parsed = parseNumericScoreCell(cell);
        if (typeof parsed === 'number') {
          foundScore = parsed;
          continue;
        }
      } else if (!foundNote) {
        foundNote = cell;
      }
    }
    if (foundScore === null) continue;
    items.push({ student, score: foundScore, note: foundNote });
  }

  return { items, skippedInvalid };
}

function parseMatrixImportRows(
  rawRows: unknown[][],
  studentsPool: Student[],
  activeExamTypes: string[]
): {
  items: { student: Student; examType: string; score: number }[];
  matchedCols: string[];
  skippedInvalid: number;
  headerFound: boolean;
  noMatchingCols: boolean;
} {
  const examLowerMap = new Map<string, string>();
  activeExamTypes.forEach((ex) => {
    examLowerMap.set(normalizeLookupText(ex), ex);
  });

  const matchExamHeader = (headerText: string): string | undefined => {
    const clean = normalizeLookupText(headerText);
    if (!clean) return undefined;
    if (examLowerMap.has(clean)) return examLowerMap.get(clean);
    const stripped = clean
      .replace(/^nilai\s+/, '')
      .replace(/\s*\(0\s*[-–]\s*100\)\s*$/, '')
      .trim();
    if (examLowerMap.has(stripped)) return examLowerMap.get(stripped);
    return undefined;
  };

  let headerRowIdx = -1;
  let nisIdx = -1;
  let nisnIdx = -1;
  let nameIdx = -1;
  const examColMap = new Map<number, string>();

  const maxHeaderScan = Math.min(6, rawRows.length);
  for (let r = 0; r < maxHeaderScan; r += 1) {
    const row = (rawRows[r] || []).map((c) => normalizeLookupText(c));
    const hasStudentCol = row.some(
      (c) => c === 'nis' || c === 'nisn' || c.includes('nama')
    );
    const hasExamCol = row.some((c) => Boolean(matchExamHeader(c)));
    if (hasStudentCol || hasExamCol) {
      headerRowIdx = r;
      row.forEach((cell, cIdx) => {
        if (nisIdx < 0 && cell === 'nis') nisIdx = cIdx;
        else if (nisnIdx < 0 && cell === 'nisn') nisnIdx = cIdx;
        else if (nameIdx < 0 && cell.includes('nama')) nameIdx = cIdx;
        else {
          const matchedExam = matchExamHeader(cell);
          if (matchedExam) {
            examColMap.set(cIdx, matchedExam);
          }
        }
      });
      break;
    }
  }

  if (headerRowIdx >= 0 && examColMap.size === 0) {
    return {
      items: [],
      matchedCols: [],
      skippedInvalid: 0,
      headerFound: true,
      noMatchingCols: true,
    };
  }

  const items: { student: Student; examType: string; score: number }[] = [];
  const matchedColSet = new Set<string>();
  let skippedInvalid = 0;
  const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

  for (let r = startRow; r < rawRows.length; r += 1) {
    const cols = (rawRows[r] || []).map((c) => String(c ?? '').trim());
    if (cols.every((c) => c === '')) continue;

    if (headerRowIdx >= 0) {
      const student = findStudentByTokens(
        studentsPool,
        nisIdx >= 0 ? cols[nisIdx] ?? '' : '',
        nisnIdx >= 0 ? cols[nisnIdx] ?? '' : '',
        nameIdx >= 0 ? cols[nameIdx] ?? '' : '',
        cols
      );
      if (!student) continue;

      examColMap.forEach((examType, colIdx) => {
        const raw = cols[colIdx] ?? '';
        const parsed = parseNumericScoreCell(raw);
        if (parsed === 'invalid') {
          skippedInvalid += 1;
          return;
        }
        if (parsed === null) return;
        matchedColSet.add(examType);
        items.push({ student, examType, score: parsed });
      });
      continue;
    }

    // Positional fallback when pasted without headers
    if (cols.length < 2) continue;
    let studentColIdx = -1;
    let student: Student | undefined;
    for (let c = 0; c < Math.min(3, cols.length); c += 1) {
      const found = findStudentByTokens(studentsPool, cols[c], cols[c], cols[c], []);
      if (found) {
        studentColIdx = c;
        student = found;
        break;
      }
    }
    if (!student || studentColIdx < 0) continue;

    let scoreStartIdx = studentColIdx + 1;
    while (scoreStartIdx < cols.length) {
      const token = cols[scoreStartIdx];
      const lower = token.toLowerCase();
      const isIdentityEcho =
        normalizeLookupText(token) === normalizeLookupText(student.name) ||
        lower === student.nis.toLowerCase() ||
        (student.nisn && lower === student.nisn.toLowerCase());
      if (isIdentityEcho) {
        scoreStartIdx += 1;
      } else {
        break;
      }
    }

    for (
      let exIdx = 0;
      exIdx < activeExamTypes.length && scoreStartIdx + exIdx < cols.length;
      exIdx += 1
    ) {
      const raw = cols[scoreStartIdx + exIdx];
      const parsed = parseNumericScoreCell(raw);
      if (parsed === 'invalid') {
        skippedInvalid += 1;
        continue;
      }
      if (parsed === null) continue;
      const examType = activeExamTypes[exIdx];
      matchedColSet.add(examType);
      items.push({ student, examType, score: parsed });
    }
  }

  return {
    items,
    matchedCols: Array.from(matchedColSet),
    skippedInvalid,
    headerFound: headerRowIdx >= 0,
    noMatchingCols: false,
  };
}

function downloadStyledGradeTemplateXlsx(params: {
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
    guideWs['!cols'] = [{ wch: 24 }, { wch: 68 }];
    XLSX.utils.book_append_sheet(wb, guideWs, 'Panduan Impor');
  }

  XLSX.writeFile(
    wb,
    params.filename.endsWith('.xlsx') ? params.filename : `${params.filename}.xlsx`
  );
}

function resolveClassNameFromToken(
  token: string,
  candidateClasses: string[]
): string | undefined {
  const clean = normalizeLookupText(token)
    .replace(/^kelas\s+/, '')
    .trim();
  if (!clean || clean === '-') return undefined;
  const exact = candidateClasses.find((c) => normalizeLookupText(c) === clean);
  if (exact) return exact;
  const compact = clean.replace(/[\s_-]+/g, '');
  if (compact) {
    return candidateClasses.find(
      (c) => normalizeLookupText(c).replace(/[\s_-]+/g, '') === compact
    );
  }
  return undefined;
}

function findStudentAcrossAllowedClasses(params: {
  allowedClasses: string[];
  preferredClasses: string[];
  studentsByClass: Map<string, Student[]>;
  nisToken: string;
  nisnToken: string;
  nameToken: string;
  fallbackCells: string[];
}): { className: string; student: Student } | undefined {
  const orderedClasses: string[] = [];
  const seen = new Set<string>();
  params.preferredClasses.forEach((cls) => {
    if (params.allowedClasses.includes(cls) && !seen.has(cls)) {
      seen.add(cls);
      orderedClasses.push(cls);
    }
  });
  params.allowedClasses.forEach((cls) => {
    if (!seen.has(cls)) {
      seen.add(cls);
      orderedClasses.push(cls);
    }
  });

  if (params.nisToken || params.nisnToken) {
    for (const cls of orderedClasses) {
      const pool = params.studentsByClass.get(cls) || [];
      const found = findStudentByTokens(
        pool,
        params.nisToken,
        params.nisnToken,
        '',
        []
      );
      if (found) return { className: cls, student: found };
    }
  }

  for (const cls of orderedClasses) {
    const pool = params.studentsByClass.get(cls) || [];
    const found = findStudentByTokens(
      pool,
      params.nisToken,
      params.nisnToken,
      params.nameToken,
      params.fallbackCells
    );
    if (found) return { className: cls, student: found };
  }
  return undefined;
}

function parseMultiClassSingleScoreRows(params: {
  sheets: { sheetName: string; rows: unknown[][] }[];
  allKnownClasses: string[];
  allowedClasses: string[];
  preferredClasses: string[];
  studentsByClass: Map<string, Student[]>;
}): {
  items: { className: string; student: Student; score: number; note: string }[];
  skippedInvalid: number;
  skippedForbidden: number;
} {
  const items: { className: string; student: Student; score: number; note: string }[] = [];
  let skippedInvalid = 0;
  let skippedForbidden = 0;

  params.sheets.forEach(({ sheetName, rows: rawRows }) => {
    const sheetClass = resolveClassNameFromToken(sheetName, params.allKnownClasses);
    let headerRowIdx = -1;
    let classIdx = -1;
    let nisIdx = -1;
    let nisnIdx = -1;
    let nameIdx = -1;
    let scoreIdx = -1;
    let noteIdx = -1;

    const maxHeaderScan = Math.min(6, rawRows.length);
    for (let r = 0; r < maxHeaderScan; r += 1) {
      const row = (rawRows[r] || []).map((c) => normalizeLookupText(c));
      const hasIdentityOrClass = row.some(
        (c) => c === 'kelas' || c === 'rombel' || c === 'nis' || c === 'nisn' || c.includes('nama')
      );
      const hasScore = row.some(
        (c) =>
          (c.includes('nilai') || c.includes('skor') || c === 'score') &&
          !c.includes('status')
      );
      if (hasIdentityOrClass || hasScore) {
        headerRowIdx = r;
        row.forEach((cell, cIdx) => {
          if (classIdx < 0 && (cell === 'kelas' || cell === 'rombel')) classIdx = cIdx;
          else if (nisIdx < 0 && cell === 'nis') nisIdx = cIdx;
          else if (nisnIdx < 0 && cell === 'nisn') nisnIdx = cIdx;
          else if (nameIdx < 0 && cell.includes('nama')) nameIdx = cIdx;
          else if (
            scoreIdx < 0 &&
            (cell.includes('nilai') || cell.includes('skor') || cell === 'score') &&
            !cell.includes('status')
          ) {
            scoreIdx = cIdx;
          } else if (
            noteIdx < 0 &&
            (cell.includes('catatan') || cell.includes('keterangan') || cell === 'ket' || cell === 'note')
          ) {
            noteIdx = cIdx;
          }
        });
        break;
      }
    }

    const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;
    for (let r = startRow; r < rawRows.length; r += 1) {
      const cols = (rawRows[r] || []).map((c) => String(c ?? '').trim());
      if (cols.every((c) => c === '')) continue;

      if (headerRowIdx >= 0) {
        const rawClsToken = classIdx >= 0 ? cols[classIdx] ?? '' : '';
        const explicitClass =
          (rawClsToken && resolveClassNameFromToken(rawClsToken, params.allKnownClasses)) ||
          sheetClass;
        if (explicitClass && !params.allowedClasses.includes(explicitClass)) {
          skippedForbidden += 1;
          continue;
        }

        const nisToken = nisIdx >= 0 ? cols[nisIdx] ?? '' : '';
        const nisnToken = nisnIdx >= 0 ? cols[nisnIdx] ?? '' : '';
        const nameToken = nameIdx >= 0 ? cols[nameIdx] ?? '' : '';

        const resolved = explicitClass
          ? (() => {
              const st = findStudentByTokens(
                params.studentsByClass.get(explicitClass) || [],
                nisToken,
                nisnToken,
                nameToken,
                cols
              );
              return st ? { className: explicitClass, student: st } : undefined;
            })()
          : findStudentAcrossAllowedClasses({
              allowedClasses: params.allowedClasses,
              preferredClasses: params.preferredClasses,
              studentsByClass: params.studentsByClass,
              nisToken,
              nisnToken,
              nameToken,
              fallbackCells: cols,
            });
        if (!resolved) continue;

        let rawScore = scoreIdx >= 0 ? cols[scoreIdx] ?? '' : '';
        if (scoreIdx < 0) {
          const candidate = cols.find(
            (c, idx) =>
              idx !== classIdx &&
              idx !== nisIdx &&
              idx !== nisnIdx &&
              idx !== nameIdx &&
              idx !== noteIdx &&
              parseNumericScoreCell(c) !== 'invalid' &&
              c !== ''
          );
          rawScore = candidate ?? '';
        }
        const parsedScore = parseNumericScoreCell(rawScore);
        if (parsedScore === 'invalid') {
          skippedInvalid += 1;
          continue;
        }
        if (parsedScore === null) continue;
        const note = noteIdx >= 0 ? cols[noteIdx] ?? '' : '';
        items.push({
          className: resolved.className,
          student: resolved.student,
          score: parsedScore,
          note,
        });
        continue;
      }

      // Positional fallback without header row
      if (cols.length < 2) continue;
      let explicitClass = sheetClass;
      let scanStart = 0;
      for (let c = 0; c < Math.min(2, cols.length); c += 1) {
        const maybeCls = resolveClassNameFromToken(cols[c], params.allKnownClasses);
        if (maybeCls) {
          explicitClass = maybeCls;
          scanStart = c + 1;
          break;
        }
      }
      if (explicitClass && !params.allowedClasses.includes(explicitClass)) {
        skippedForbidden += 1;
        continue;
      }

      const idCandidates = cols.slice(scanStart, scanStart + 3);
      const resolved = explicitClass
        ? (() => {
            const pool = params.studentsByClass.get(explicitClass) || [];
            const st = findStudentByTokens(pool, '', '', '', idCandidates);
            return st ? { className: explicitClass, student: st } : undefined;
          })()
        : findStudentAcrossAllowedClasses({
            allowedClasses: params.allowedClasses,
            preferredClasses: params.preferredClasses,
            studentsByClass: params.studentsByClass,
            nisToken: '',
            nisnToken: '',
            nameToken: '',
            fallbackCells: idCandidates,
          });
      if (!resolved) continue;

      let foundScore: number | null = null;
      let foundNote = '';
      for (let c = scanStart; c < cols.length; c += 1) {
        const cell = cols[c];
        if (!cell || cell === '-') continue;
        const lower = cell.toLowerCase();
        if (
          normalizeLookupText(cell) === normalizeLookupText(resolved.student.name) ||
          lower === resolved.student.nis.toLowerCase() ||
          (resolved.student.nisn && lower === resolved.student.nisn.toLowerCase()) ||
          normalizeLookupText(cell) === normalizeLookupText(resolved.className)
        ) {
          continue;
        }
        if (lower === 'tuntas' || lower === 'remedial' || lower === 'belum diisi') {
          continue;
        }
        if (foundScore === null) {
          const parsed = parseNumericScoreCell(cell);
          if (typeof parsed === 'number') {
            foundScore = parsed;
            continue;
          }
        } else if (!foundNote) {
          foundNote = cell;
        }
      }
      if (foundScore === null) continue;
      items.push({
        className: resolved.className,
        student: resolved.student,
        score: foundScore,
        note: foundNote,
      });
    }
  });

  return { items, skippedInvalid, skippedForbidden };
}

function parseMultiClassMatrixRows(params: {
  sheets: { sheetName: string; rows: unknown[][] }[];
  allKnownClasses: string[];
  allowedClasses: string[];
  preferredClasses: string[];
  studentsByClass: Map<string, Student[]>;
  examTypesByClass: Map<string, string[]>;
  unionExamTypes: string[];
}): {
  items: { className: string; student: Student; examType: string; score: number }[];
  matchedCols: string[];
  skippedInvalid: number;
  skippedForbidden: number;
  noMatchingCols: boolean;
} {
  const unionLowerMap = new Map<string, string>();
  params.unionExamTypes.forEach((ex) => {
    unionLowerMap.set(normalizeLookupText(ex), ex);
  });

  const matchExamHeader = (headerText: string): string | undefined => {
    const clean = normalizeLookupText(headerText);
    if (!clean) return undefined;
    if (unionLowerMap.has(clean)) return unionLowerMap.get(clean);
    const stripped = clean
      .replace(/^nilai\s+/, '')
      .replace(/\s*\(0\s*[-–]\s*100\)\s*$/, '')
      .trim();
    if (unionLowerMap.has(stripped)) return unionLowerMap.get(stripped);
    return undefined;
  };

  const items: { className: string; student: Student; examType: string; score: number }[] = [];
  const matchedColSet = new Set<string>();
  let skippedInvalid = 0;
  let skippedForbidden = 0;
  let sawHeaderWithZeroMatches = false;

  params.sheets.forEach(({ sheetName, rows: rawRows }) => {
    const sheetClass = resolveClassNameFromToken(sheetName, params.allKnownClasses);
    let headerRowIdx = -1;
    let classIdx = -1;
    let nisIdx = -1;
    let nisnIdx = -1;
    let nameIdx = -1;
    const examColMap = new Map<number, string>();

    const maxHeaderScan = Math.min(6, rawRows.length);
    for (let r = 0; r < maxHeaderScan; r += 1) {
      const row = (rawRows[r] || []).map((c) => normalizeLookupText(c));
      const hasIdentityOrClass = row.some(
        (c) => c === 'kelas' || c === 'rombel' || c === 'nis' || c === 'nisn' || c.includes('nama')
      );
      const hasExam = row.some((c) => Boolean(matchExamHeader(c)));
      if (hasIdentityOrClass || hasExam) {
        headerRowIdx = r;
        row.forEach((cell, cIdx) => {
          if (classIdx < 0 && (cell === 'kelas' || cell === 'rombel')) classIdx = cIdx;
          else if (nisIdx < 0 && cell === 'nis') nisIdx = cIdx;
          else if (nisnIdx < 0 && cell === 'nisn') nisnIdx = cIdx;
          else if (nameIdx < 0 && cell.includes('nama')) nameIdx = cIdx;
          else {
            const matchedExam = matchExamHeader(cell);
            if (matchedExam) examColMap.set(cIdx, matchedExam);
          }
        });
        break;
      }
    }

    if (headerRowIdx >= 0 && examColMap.size === 0) {
      sawHeaderWithZeroMatches = true;
      return;
    }

    const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;
    for (let r = startRow; r < rawRows.length; r += 1) {
      const cols = (rawRows[r] || []).map((c) => String(c ?? '').trim());
      if (cols.every((c) => c === '')) continue;

      if (headerRowIdx >= 0) {
        const rawClsToken = classIdx >= 0 ? cols[classIdx] ?? '' : '';
        const explicitClass =
          (rawClsToken && resolveClassNameFromToken(rawClsToken, params.allKnownClasses)) ||
          sheetClass;
        if (explicitClass && !params.allowedClasses.includes(explicitClass)) {
          skippedForbidden += 1;
          continue;
        }

        const nisToken = nisIdx >= 0 ? cols[nisIdx] ?? '' : '';
        const nisnToken = nisnIdx >= 0 ? cols[nisnIdx] ?? '' : '';
        const nameToken = nameIdx >= 0 ? cols[nameIdx] ?? '' : '';

        const resolved = explicitClass
          ? (() => {
              const st = findStudentByTokens(
                params.studentsByClass.get(explicitClass) || [],
                nisToken,
                nisnToken,
                nameToken,
                cols
              );
              return st ? { className: explicitClass, student: st } : undefined;
            })()
          : findStudentAcrossAllowedClasses({
              allowedClasses: params.allowedClasses,
              preferredClasses: params.preferredClasses,
              studentsByClass: params.studentsByClass,
              nisToken,
              nisnToken,
              nameToken,
              fallbackCells: cols,
            });
        if (!resolved) continue;

        const classExamCols = params.examTypesByClass.get(resolved.className) || params.unionExamTypes;
        const classExamLowerMap = new Map<string, string>();
        classExamCols.forEach((ex) => classExamLowerMap.set(normalizeLookupText(ex), ex));

        examColMap.forEach((examType, colIdx) => {
          const targetExamName = classExamLowerMap.get(normalizeLookupText(examType));
          if (!targetExamName) return;
          const raw = cols[colIdx] ?? '';
          const parsed = parseNumericScoreCell(raw);
          if (parsed === 'invalid') {
            skippedInvalid += 1;
            return;
          }
          if (parsed === null) return;
          matchedColSet.add(targetExamName);
          items.push({
            className: resolved.className,
            student: resolved.student,
            examType: targetExamName,
            score: parsed,
          });
        });
        continue;
      }

      // Positional fallback without header row
      if (cols.length < 2) continue;
      let explicitClass = sheetClass;
      let scanStart = 0;
      for (let c = 0; c < Math.min(2, cols.length); c += 1) {
        const maybeCls = resolveClassNameFromToken(cols[c], params.allKnownClasses);
        if (maybeCls) {
          explicitClass = maybeCls;
          scanStart = c + 1;
          break;
        }
      }
      if (explicitClass && !params.allowedClasses.includes(explicitClass)) {
        skippedForbidden += 1;
        continue;
      }

      const idCandidates = cols.slice(scanStart, scanStart + 3);
      const resolved = explicitClass
        ? (() => {
            const st = findStudentByTokens(
              params.studentsByClass.get(explicitClass) || [],
              '',
              '',
              '',
              idCandidates
            );
            return st ? { className: explicitClass, student: st } : undefined;
          })()
        : findStudentAcrossAllowedClasses({
            allowedClasses: params.allowedClasses,
            preferredClasses: params.preferredClasses,
            studentsByClass: params.studentsByClass,
            nisToken: '',
            nisnToken: '',
            nameToken: '',
            fallbackCells: idCandidates,
          });
      if (!resolved) continue;

      let scoreStartIdx = scanStart;
      while (scoreStartIdx < cols.length) {
        const tok = cols[scoreStartIdx];
        const lower = tok.toLowerCase();
        const isIdentityEcho =
          normalizeLookupText(tok) === normalizeLookupText(resolved.student.name) ||
          lower === resolved.student.nis.toLowerCase() ||
          (resolved.student.nisn && lower === resolved.student.nisn.toLowerCase()) ||
          normalizeLookupText(tok) === normalizeLookupText(resolved.className);
        if (isIdentityEcho) {
          scoreStartIdx += 1;
        } else {
          break;
        }
      }

      const classExamCols = params.examTypesByClass.get(resolved.className) || params.unionExamTypes;
      for (
        let exIdx = 0;
        exIdx < classExamCols.length && scoreStartIdx + exIdx < cols.length;
        exIdx += 1
      ) {
        const raw = cols[scoreStartIdx + exIdx];
        const parsed = parseNumericScoreCell(raw);
        if (parsed === 'invalid') {
          skippedInvalid += 1;
          continue;
        }
        if (parsed === null) continue;
        const examType = classExamCols[exIdx];
        matchedColSet.add(examType);
        items.push({
          className: resolved.className,
          student: resolved.student,
          examType,
          score: parsed,
        });
      }
    }
  });

  return {
    items,
    matchedCols: Array.from(matchedColSet),
    skippedInvalid,
    skippedForbidden,
    noMatchingCols: items.length === 0 && sawHeaderWithZeroMatches,
  };
}

export function GradesView({
  db,
  onDirtyChange,
  onUpsertGradesBatch,
  onDeleteGradesForStudents,
  onDeleteGradesByIds,
  onMoveGradesSubject,
  onUpsertGradeMatrix,
  onDeleteGradeMatrix,
  onRenameGradeMatrixColumn,
  onDeleteGradeMatrixColumn,
  onToast,
  onConfirm,
}: GradesViewProps) {
  const { students, teachers, grades, schedules, settings, session } = db;
  const gradeMatrices = db.gradeMatrices || [];
  const roleScope = useMemo(() => resolveUserRoleScope(db), [db]);
  const { caps } = roleScope;

  const [activeSubMenu, setActiveSubMenu] = useState<GradesSubMenu>('daily');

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

  const subjectOptions = useMemo(() => {
    const set = new Set(settings.masterSubjects);
    teachers.forEach((t) => {
      getTeacherSubjects(t).forEach((subj) => set.add(subj));
    });
    const base = Array.from(set);
    if (roleScope.allowedSubjects === null) return base;
    const allowedLower = new Set(roleScope.allowedSubjects.map((s) => s.toLowerCase()));
    return base.filter((s) => allowedLower.has(s.toLowerCase()));
  }, [settings.masterSubjects, teachers, roleScope.allowedSubjects]);

  const resolveSubjectForClass = (cls: string, currentSubject: string): string => {
    if (!cls) return subjectOptions.length === 1 ? subjectOptions[0] : currentSubject;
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
    if (autoSubject) return autoSubject;
    if (matchedSubjects.length > 1) {
      const keepExistingForPureAdmin =
        !roleScope.matchedTeacher &&
        caps.isAdmin &&
        currentSubject &&
        matchedSubjects.some((s) => s.toLowerCase() === currentSubject.toLowerCase());
      return keepExistingForPureAdmin ? currentSubject : '';
    }
    return subjectOptions.length === 1 ? subjectOptions[0] : currentSubject;
  };

  // Sub-menu 1 state (Input Nilai Harian)
  const [dailyClass, setDailyClass] = useState<string>('');
  const [dailySubject, setDailySubject] = useState<string>('');
  const [dailyDate, setDailyDate] = useState<string>(() => getTodayISO());
  const [dailyLabel, setDailyLabel] = useState<string>('');
  const [dailyDraft, setDailyDraft] = useState<
    Record<string, { score: string; note: string; marker: GradeRowMarker }>
  >({});
  const [dailyDirty, setDailyDirty] = useState(false);
  const [selectedDailyStudentIds, setSelectedDailyStudentIds] = useState<Set<string>>(new Set());
  const [showDailyImportBox, setShowDailyImportBox] = useState(false);
  const [dailyPasteText, setDailyPasteText] = useState('');
  const dailyFileInputRef = useRef<HTMLInputElement | null>(null);
  const [copyTargetExamType, setCopyTargetExamType] = useState<string>(
    () => settings.masterExamTypes[0] || ''
  );

  // Sub-menu 2 state (Input Nilai per Jenis Ujian)
  const [selectedClass, setSelectedClass] = useState<string>('');
  const [selectedSubject, setSelectedSubject] = useState<string>('');
  const [selectedExamType, setSelectedExamType] = useState<string>('');
  const [selectedExamStudentIds, setSelectedExamStudentIds] = useState<Set<string>>(new Set());
  const [showImportBox, setShowImportBox] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [draftScores, setDraftScores] = useState<
    Record<string, { score: string; note: string; marker: GradeRowMarker }>
  >({});
  const [examDirty, setExamDirty] = useState(false);

  // Sub-menu 3 state (Matrix)
  const [matrixClass, setMatrixClass] = useState<string>('');
  const [matrixSubject, setMatrixSubject] = useState<string>('');
  const [matrixDraft, setMatrixDraft] = useState<Record<string, string>>({});
  const [matrixDirty, setMatrixDirty] = useState(false);
  const [selectedMatrixIds, setSelectedMatrixIds] = useState<Set<string>>(new Set());
  const [detailStudent, setDetailStudent] = useState<Student | null>(null);
  const [showColumnManager, setShowColumnManager] = useState(false);
  const [newColumnName, setNewColumnName] = useState('');
  const [editingColName, setEditingColName] = useState<string | null>(null);
  const [editingColValue, setEditingColValue] = useState('');
  const [copySourceMatrixId, setCopySourceMatrixId] = useState('');
  const [showMatrixImportBox, setShowMatrixImportBox] = useState(false);
  const [matrixPasteText, setMatrixPasteText] = useState('');
  const matrixFileInputRef = useRef<HTMLInputElement | null>(null);
  const prevMatrixContextRef = useRef('');

  // Multi-class import & template modal state
  const [multiImportOpen, setMultiImportOpen] = useState(false);
  const [multiMode, setMultiMode] = useState<GradesSubMenu>('exam');
  const [multiSubject, setMultiSubject] = useState<string>('');
  const [multiExamType, setMultiExamType] = useState<string>('');
  const [multiDailyDate, setMultiDailyDate] = useState<string>(() => getTodayISO());
  const [multiDailyLabel, setMultiDailyLabel] = useState<string>('');
  const [multiSelectedClasses, setMultiSelectedClasses] = useState<string[]>([]);
  const [multiPasteText, setMultiPasteText] = useState('');
  const multiFileInputRef = useRef<HTMLInputElement | null>(null);

  // Move / Edit Subject modal state
  const [moveSubjectOpen, setMoveSubjectOpen] = useState(false);
  const [moveSourceSubject, setMoveSourceSubject] = useState<string>('');
  const [moveTargetSubject, setMoveTargetSubject] = useState<string>('');
  const [moveScopeMode, setMoveScopeMode] = useState<'exam' | 'daily' | 'all'>('all');
  const [moveSelectedExamType, setMoveSelectedExamType] = useState<string>('');
  const [moveSelectedDailyKey, setMoveSelectedDailyKey] = useState<string>('');
  const [moveSelectedClasses, setMoveSelectedClasses] = useState<string[]>([]);
  const [moveOnlyCheckedStudents, setMoveOnlyCheckedStudents] = useState(false);
  const [moveOverwriteExisting, setMoveOverwriteExisting] = useState(false);
  const [moveDeleteSource, setMoveDeleteSource] = useState(true);

  useEffect(() => {
    const hasUnsaved =
      (activeSubMenu === 'daily' && dailyDirty) ||
      (activeSubMenu === 'exam' && examDirty) ||
      (activeSubMenu === 'matrix' && matrixDirty);
    onDirtyChange?.(hasUnsaved);
    return () => {
      onDirtyChange?.(false);
    };
  }, [activeSubMenu, dailyDirty, examDirty, matrixDirty, onDirtyChange]);

  const confirmDiscardGradesIfDirty = (
    isDirty: boolean,
    clearDirty: () => void,
    scopeLabel: string,
    onProceed: () => void
  ) => {
    if (!isDirty) {
      onProceed();
      return;
    }
    onConfirm({
      title: `Perubahan ${scopeLabel} Belum Disimpan`,
      description: `Ada perubahan ${scopeLabel.toLowerCase()} yang belum disimpan. Jika Anda berpindah sekarang, perubahan tersebut akan hilang.`,
      confirmLabel: 'Abaikan Perubahan',
      cancelLabel: 'Tetap di Sini',
      danger: true,
      onConfirm: () => {
        clearDirty();
        onProceed();
      },
    });
  };

  useEffect(() => {
    setSelectedDailyStudentIds(new Set());
    setSelectedExamStudentIds(new Set());
    setSelectedMatrixIds(new Set());
  }, [session.academicYear, session.semester]);

  const handleSwitchSubMenu = (nextMenu: GradesSubMenu) => {
    if (nextMenu === activeSubMenu) return;
    const currentDirty =
      activeSubMenu === 'daily'
        ? dailyDirty
        : activeSubMenu === 'exam'
        ? examDirty
        : matrixDirty;
    const clearCurrentDirty = () => {
      if (activeSubMenu === 'daily') setDailyDirty(false);
      else if (activeSubMenu === 'exam') setExamDirty(false);
      else setMatrixDirty(false);
    };
    const scopeLabel =
      activeSubMenu === 'daily'
        ? 'Nilai Harian'
        : activeSubMenu === 'exam'
        ? 'Nilai Ujian'
        : 'Matriks Nilai';

    confirmDiscardGradesIfDirty(currentDirty, clearCurrentDirty, scopeLabel, () => {
      if (nextMenu === 'exam') {
        if (!selectedClass && dailyClass) setSelectedClass(dailyClass);
        if (!selectedSubject && dailySubject) setSelectedSubject(dailySubject);
      } else if (nextMenu === 'matrix') {
        if (!matrixClass && (dailyClass || selectedClass)) {
          setMatrixClass(dailyClass || selectedClass);
        }
        if (!matrixSubject && (dailySubject || selectedSubject)) {
          setMatrixSubject(dailySubject || selectedSubject);
        }
      }
      setActiveSubMenu(nextMenu);
    });
  };

  const findPeriodGrade = (
    cls: string,
    subj: string,
    examType: string,
    studentId: string
  ): GradeEntry | undefined => {
    const id = makeGradeId(
      session.academicYear,
      session.semester,
      cls,
      subj,
      examType,
      studentId
    );
    return (
      grades.find((g) => g.id === id) ||
      grades.find(
        (g) =>
          g.academicYear === session.academicYear &&
          g.semester === session.semester &&
          g.className === cls &&
          g.subject === subj &&
          g.examType === examType &&
          g.studentId === studentId
      )
    );
  };

  // =========================================================================
  // SUB-MENU 1: INPUT NILAI HARIAN
  // =========================================================================
  const dailyExamType = useMemo(
    () => (dailyDate ? makeDailyGradeExamType(dailyDate, dailyLabel) : ''),
    [dailyDate, dailyLabel]
  );

  const hasDailySelection = Boolean(dailyClass && dailySubject && dailyDate);
  const canEditDaily = Boolean(
    hasDailySelection && roleScope.canWriteGradeFor(dailyClass, dailySubject)
  );

  const assignedDailyTeachers = useMemo(
    () =>
      dailyClass
        ? findTeachersForClassAndSubject(teachers, dailyClass, dailySubject)
        : [],
    [teachers, dailyClass, dailySubject]
  );

  const dailyTargetExamTypes = useMemo(
    () =>
      resolveGradeMatrixColumns({
        gradeMatrices,
        grades,
        settings,
        academicYear: session.academicYear,
        semester: session.semester,
        className: dailyClass,
        subject: dailySubject,
        viewerEmail: session.email,
        preferredOwnerEmails: assignedDailyTeachers.map((t) => t.email),
      }).examTypes,
    [
      gradeMatrices,
      grades,
      settings,
      session.academicYear,
      session.semester,
      dailyClass,
      dailySubject,
      session.email,
      assignedDailyTeachers,
    ]
  );

  useEffect(() => {
    if (!copyTargetExamType && dailyTargetExamTypes.length > 0) {
      setCopyTargetExamType(dailyTargetExamTypes[0]);
    } else if (
      copyTargetExamType &&
      dailyTargetExamTypes.length > 0 &&
      !dailyTargetExamTypes.includes(copyTargetExamType)
    ) {
      setCopyTargetExamType(dailyTargetExamTypes[0]);
    }
  }, [dailyTargetExamTypes, copyTargetExamType]);

  const totalDailySessionsInPeriod = useMemo(() => {
    if (caps.isGuruBk) return 0;
    const keys = new Set<string>();
    const allowedClassSet =
      roleScope.allowedClasses !== null ? new Set(roleScope.allowedClasses) : null;
    grades.forEach((g) => {
      if (
        g.academicYear === session.academicYear &&
        g.semester === session.semester &&
        isDailyGradeExamType(g.examType) &&
        (g.score !== null || g.note.trim() !== '' || g.marker !== 'neutral')
      ) {
        if (allowedClassSet && !allowedClassSet.has(g.className)) return;
        if (caps.isGuruMapel && !roleScope.canWriteGradeFor(g.className, g.subject)) return;
        keys.add(`${g.className}__${g.subject}__${g.examType}`);
      }
    });
    return keys.size;
  }, [grades, session.academicYear, session.semester, caps.isGuruBk, caps.isGuruMapel, roleScope]);

  const dailyStudents = useMemo(() => {
    if (!dailyClass) return [];
    const baseStudents = getStudentsForClass(
      students,
      dailyClass,
      settings.specialClassMemberships
    );
    const baseIdSet = new Set(baseStudents.map((s) => s.id));
    const historicalIds = new Set(
      grades
        .filter(
          (g) =>
            g.academicYear === session.academicYear &&
            g.semester === session.semester &&
            g.className === dailyClass
        )
        .map((g) => g.studentId)
    );
    return students
      .filter((s) => baseIdSet.has(s.id) || historicalIds.has(s.id))
      .sort(compareStudentsByClassAndAbsent);
  }, [
    students,
    grades,
    session.academicYear,
    session.semester,
    dailyClass,
    settings.specialClassMemberships,
  ]);

  const savedDailySessions = useMemo(() => {
    if (!dailyClass || !dailySubject) return [];
    const sessionMap = new Map<
      string,
      {
        examType: string;
        date: string;
        label: string;
        entries: GradeEntry[];
        scores: number[];
      }
    >();

    grades.forEach((g) => {
      if (
        g.academicYear !== session.academicYear ||
        g.semester !== session.semester ||
        g.className !== dailyClass ||
        g.subject !== dailySubject
      ) {
        return;
      }
      const parsed = parseDailyGradeExamType(g.examType);
      if (!parsed) return;
      if (g.score === null && g.note.trim() === '' && g.marker === 'neutral') return;

      const cur = sessionMap.get(g.examType) ?? {
        examType: g.examType,
        date: parsed.date,
        label: parsed.label,
        entries: [],
        scores: [],
      };
      cur.entries.push(g);
      if (g.score !== null) cur.scores.push(g.score);
      sessionMap.set(g.examType, cur);
    });

    return Array.from(sessionMap.values())
      .map((item) => ({
        examType: item.examType,
        date: item.date,
        label: item.label,
        displayLabel: formatDailyGradeLabel(item.examType),
        filledCount: item.scores.length,
        avgScore:
          item.scores.length > 0
            ? item.scores.reduce((a, b) => a + b, 0) / item.scores.length
            : null,
        entries: item.entries,
      }))
      .sort((a, b) => b.date.localeCompare(a.date) || a.label.localeCompare(b.label));
  }, [grades, session.academicYear, session.semester, dailyClass, dailySubject]);

  const currentSavedDailySession = useMemo(
    () => savedDailySessions.find((s) => s.examType === dailyExamType) || null,
    [savedDailySessions, dailyExamType]
  );

  const dailyStudentAverages = useMemo(() => {
    const map = new Map<string, { sum: number; count: number; avg: number }>();
    savedDailySessions.forEach((sess) => {
      sess.entries.forEach((g) => {
        if (g.score === null) return;
        const cur = map.get(g.studentId) ?? { sum: 0, count: 0, avg: 0 };
        cur.sum += g.score;
        cur.count += 1;
        cur.avg = cur.sum / cur.count;
        map.set(g.studentId, cur);
      });
    });
    return map;
  }, [savedDailySessions]);

  useEffect(() => {
    const next: Record<string, { score: string; note: string; marker: GradeRowMarker }> = {};
    dailyStudents.forEach((st) => {
      const found =
        dailyClass && dailySubject && dailyExamType
          ? findPeriodGrade(dailyClass, dailySubject, dailyExamType, st.id)
          : undefined;
      next[st.id] = {
        score: found && found.score !== null ? String(found.score) : '',
        note: found?.note ?? '',
        marker: found?.marker ?? 'neutral',
      };
    });
    setDailyDraft(next);
    setDailyDirty(false);
  }, [
    dailyStudents,
    grades,
    session.academicYear,
    session.semester,
    dailyClass,
    dailySubject,
    dailyExamType,
  ]);

  const dailyLiveStats = useMemo(() => {
    const vals: number[] = [];
    dailyStudents.forEach((st) => {
      const raw = dailyDraft[st.id]?.score;
      if (raw !== undefined && raw.trim() !== '') {
        const num = Number(raw);
        if (!Number.isNaN(num)) vals.push(num);
      }
    });
    return {
      filledCount: vals.length,
      average: vals.length > 0 ? vals.reduce((a, b) => a + b, 0) / vals.length : null,
    };
  }, [dailyStudents, dailyDraft]);

  const handleDailyScoreChange = (studentId: string, val: string) => {
    if (val === '') {
      setDailyDraft((prev) => ({
        ...prev,
        [studentId]: { ...(prev[studentId] || { note: '', marker: 'neutral' }), score: '' },
      }));
      setDailyDirty(true);
      return;
    }
    const num = Number(val);
    if (Number.isNaN(num)) return;
    const clamped = Math.max(0, Math.min(100, num));
    setDailyDraft((prev) => ({
      ...prev,
      [studentId]: {
        ...(prev[studentId] || { note: '', marker: 'neutral' }),
        score: String(clamped),
      },
    }));
    setDailyDirty(true);
  };

  const handleDailyAutoKkm75 = () => {
    const targetStudents =
      selectedDailyStudentIds.size > 0
        ? dailyStudents.filter((st) => selectedDailyStudentIds.has(st.id))
        : dailyStudents;
    const adjusted = targetStudents.reduce((acc, st) => {
      const current = dailyDraft[st.id];
      const raw = current?.score ?? '';
      const num = raw.trim() === '' ? null : Number(raw);
      return num === null || (!Number.isNaN(num) && num < 75) ? acc + 1 : acc;
    }, 0);
    if (adjusted === 0) {
      onToast('info', 'Semua nilai harian siswa pada daftar ini sudah mencapai KKM 75.');
      return;
    }
    setDailyDraft((prev) => {
      const next = { ...prev };
      targetStudents.forEach((st) => {
        const current = next[st.id] ?? { score: '', note: '', marker: 'neutral' as GradeRowMarker };
        const num = current.score.trim() === '' ? null : Number(current.score);
        if (num === null || (!Number.isNaN(num) && num < 75)) {
          next[st.id] = {
            ...current,
            score: '75',
            marker:
              current.marker === 'neutral' ||
              current.marker === 'red' ||
              current.marker === 'yellow'
                ? 'green'
                : current.marker,
          };
        }
      });
      return next;
    });
    setDailyDirty(true);
    onToast(
      'success',
      `${adjusted} nilai harian langsung diisi KKM 75. Klik "Simpan Nilai Harian" untuk menyimpan.`
    );
  };

  const handleSaveDailyGrades = () => {
    if (!dailyClass || !dailySubject || !dailyDate || !dailyExamType) {
      onToast('error', 'Pilih Kelas, Mata Pelajaran, dan Tanggal terlebih dahulu.');
      return;
    }
    if (!canEditDaily) {
      onToast('error', 'Anda tidak memiliki izin mengubah nilai harian pada kelas/mapel ini.');
      return;
    }

    const now = new Date().toISOString();
    const payload: GradeEntry[] = [];
    const emptyExistingIds: string[] = [];

    dailyStudents.forEach((st) => {
      const row = dailyDraft[st.id] ?? { score: '', note: '', marker: 'neutral' };
      const parsed = row.score.trim() === '' ? null : Math.max(0, Math.min(100, Number(row.score)));
      const cleanScore = parsed !== null && !Number.isNaN(parsed) ? parsed : null;
      const cleanNote = row.note.trim();
      const existing = findPeriodGrade(dailyClass, dailySubject, dailyExamType, st.id);

      if (cleanScore === null && !cleanNote && row.marker === 'neutral') {
        if (existing) emptyExistingIds.push(existing.id);
        return;
      }

      payload.push({
        id:
          existing?.id ||
          makeGradeId(
            session.academicYear,
            session.semester,
            dailyClass,
            dailySubject,
            dailyExamType,
            st.id
          ),
        className: dailyClass,
        subject: dailySubject,
        examType: dailyExamType,
        studentId: st.id,
        score: cleanScore,
        note: cleanNote,
        marker: row.marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      });
    });

    if (payload.length === 0 && emptyExistingIds.length === 0) {
      onToast('error', 'Isi minimal satu nilai atau catatan siswa sebelum menyimpan.');
      return;
    }

    if (emptyExistingIds.length > 0) {
      onDeleteGradesByIds(emptyExistingIds);
    }
    if (payload.length > 0) {
      onUpsertGradesBatch(payload);
    }

    setDailyDirty(false);
    onToast(
      'success',
      `Nilai ${formatDailyGradeLabel(dailyExamType)} (${dailySubject} · ${dailyClass}) berhasil disimpan.`
    );
  };

  const handleClearDailyStudents = (studentIds: string[], label: string) => {
    if (!canEditDaily) {
      onToast('error', 'Anda tidak memiliki izin menghapus nilai harian pada kelas/mapel ini.');
      return;
    }
    if (studentIds.length === 0 || !dailyExamType) return;
    onConfirm({
      title: 'Kosongkan / Hapus Nilai Harian',
      description: `Hapus nilai ${formatDailyGradeLabel(dailyExamType)} (${dailySubject}) untuk ${label}?`,
      confirmLabel: 'Hapus Nilai',
      danger: true,
      onConfirm: () => {
        const idsToDelete: string[] = [];
        studentIds.forEach((studentId) => {
          const existing = findPeriodGrade(dailyClass, dailySubject, dailyExamType, studentId);
          if (existing) idsToDelete.push(existing.id);
          else {
            idsToDelete.push(
              makeGradeId(
                session.academicYear,
                session.semester,
                dailyClass,
                dailySubject,
                dailyExamType,
                studentId
              )
            );
          }
        });
        onDeleteGradesByIds(idsToDelete);
        setDailyDraft((prev) => {
          const next = { ...prev };
          studentIds.forEach((id) => {
            next[id] = { score: '', note: '', marker: 'neutral' };
          });
          return next;
        });
        setSelectedDailyStudentIds((prev) => {
          const next = new Set(prev);
          studentIds.forEach((id) => next.delete(id));
          return next;
        });
        setDailyDirty(false);
        onToast('success', `Nilai harian untuk ${label} berhasil dikosongkan.`);
      },
    });
  };

  const handleDeleteDailySession = (examTypeKey: string, displayLabel: string) => {
    if (!canEditDaily) {
      onToast('error', 'Anda tidak memiliki izin menghapus sesi nilai harian pada kelas/mapel ini.');
      return;
    }
    const matchedIds = grades
      .filter(
        (g) =>
          g.academicYear === session.academicYear &&
          g.semester === session.semester &&
          g.className === dailyClass &&
          g.subject === dailySubject &&
          g.examType === examTypeKey
      )
      .map((g) => g.id);

    if (matchedIds.length === 0) return;

    onConfirm({
      title: 'Hapus Sesi Nilai Harian',
      description: `Hapus seluruh data "${displayLabel}" untuk ${dailySubject} · Kelas ${dailyClass}?`,
      confirmLabel: 'Hapus Sesi',
      danger: true,
      onConfirm: () => {
        onDeleteGradesByIds(matchedIds);
        setDailyDirty(false);
        onToast('success', `Sesi "${displayLabel}" berhasil dihapus.`);
      },
    });
  };

  const handleDownloadDailyTemplate = () => {
    const rows: (string | number)[][] =
      dailyStudents.length > 0
        ? dailyStudents.map((st, idx) => {
            const rawScore = (dailyDraft[st.id]?.score ?? '').trim();
            const parsedScore = rawScore === '' ? '' : Number(rawScore);
            return [
              idx + 1,
              st.nis,
              st.nisn || '',
              st.name,
              parsedScore !== '' && !Number.isNaN(parsedScore) ? parsedScore : '',
              dailyDraft[st.id]?.note ?? '',
            ];
          })
        : [
            [1, '25001', '0091234501', 'Contoh Siswa 1', 85, 'Aktif di kelas'],
            [2, '25002', '0091234502', 'Contoh Siswa 2', 78, ''],
          ];

    const sessionLabel = dailyExamType
      ? formatDailyGradeLabel(dailyExamType)
      : formatShortDateId(dailyDate);
    downloadStyledGradeTemplateXlsx({
      sheetName: 'Template Nilai Harian',
      headers: ['No', 'NIS', 'NISN', 'Nama Siswa', 'Nilai (0-100)', 'Catatan'],
      rows,
      colWidths: [6, 14, 16, 30, 16, 28],
      filename: `Template_Nilai_Harian_${sanitizeGradeFilePart(dailyClass || 'Kelas')}_${dailyDate}.xlsx`,
      guideRows: [
        ['Panduan Impor Nilai Harian', ''],
        ['Kelas', dailyClass || '-'],
        ['Mata Pelajaran', dailySubject || '-'],
        ['Tanggal / Sesi', sessionLabel],
        ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
        ['Aturan Pengisian', 'Isi kolom "Nilai (0-100)" dengan angka 0 s.d. 100 (boleh desimal, mis. 85.5 atau 85,5).'],
        ['Kolom Identitas', 'Jangan ubah kolom NIS / NISN / Nama Siswa agar pencocokan data siswa akurat.'],
        ['Sel Kosong', 'Baris yang kolom nilainya dikosongkan tidak akan mengubah/menghapus nilai yang sudah ada.'],
      ],
    });
    onToast('success', 'Template Excel (.xlsx) Nilai Harian berhasil diunduh.');
  };

  const applyImportedDailyRows = (rawRows: unknown[][], sourceLabel?: string) => {
    if (!canEditDaily) {
      onToast('error', 'Anda tidak memiliki izin mengimpor nilai harian pada kelas/mapel ini.');
      return;
    }
    if (!dailyExamType) return;
    const { items, skippedInvalid } = parseSingleScoreImportRows(rawRows, dailyStudents);
    if (items.length === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format angka nilai tidak valid. Pastikan nilai berupa angka 0–100 dan NIS/Nama sesuai siswa kelas ini.'
          : 'Tidak ada baris nilai yang cocok dengan NIS/NISN/Nama siswa di kelas ini.'
      );
      return;
    }

    const now = new Date().toISOString();
    const dedupMap = new Map<string, GradeEntry>();
    items.forEach(({ student, score, note }) => {
      const existing = findPeriodGrade(dailyClass, dailySubject, dailyExamType, student.id);
      const marker: GradeRowMarker = score >= 75 ? 'green' : 'yellow';
      dedupMap.set(student.id, {
        id:
          existing?.id ||
          makeGradeId(
            session.academicYear,
            session.semester,
            dailyClass,
            dailySubject,
            dailyExamType,
            student.id
          ),
        className: dailyClass,
        subject: dailySubject,
        examType: dailyExamType,
        studentId: student.id,
        score,
        note: note || existing?.note || '',
        marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      });
    });
    const updates = Array.from(dedupMap.values());

    onConfirm({
      title: 'Simpan Data Impor Nilai Harian?',
      description: `Ditemukan ${updates.length} nilai siswa${sourceLabel ? ` dari ${sourceLabel}` : ''} untuk ${formatDailyGradeLabel(dailyExamType)} (${dailySubject} · Kelas ${dailyClass}). Simpan sekarang?`,
      confirmLabel: 'Ya, Simpan Nilai',
      onConfirm: () => {
        onUpsertGradesBatch(updates);
        setDailyDirty(false);
        setShowDailyImportBox(false);
        setDailyPasteText('');
        onToast('success', `${updates.length} nilai harian siswa berhasil diimpor & disimpan.`);
      },
      onCancel: () => {
        onToast('info', 'Impor nilai harian dibatalkan.');
      },
    });
  };

  const handleImportDailyPaste = () => {
    const matrix = parsePasteTextToMatrix(dailyPasteText);
    if (matrix.length === 0) {
      onToast('error', 'Tempelkan baris nilai dari Excel/CSV terlebih dahulu.');
      return;
    }
    applyImportedDailyRows(matrix);
  };

  const handleImportDailyFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const first = wb.SheetNames[0];
      if (!first) return;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[first], {
        header: 1,
        defval: '',
      });
      applyImportedDailyRows(rows, `file "${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (dailyFileInputRef.current) dailyFileInputRef.current.value = '';
    }
  };

  const toggleSelectDailyStudent = (id: string) => {
    setSelectedDailyStudentIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllDailyStudents = () => {
    if (
      dailyStudents.length > 0 &&
      dailyStudents.every((s) => selectedDailyStudentIds.has(s.id))
    ) {
      setSelectedDailyStudentIds(new Set());
    } else {
      setSelectedDailyStudentIds(new Set(dailyStudents.map((s) => s.id)));
    }
  };

  const exportDailyStudents = useMemo(() => {
    if (selectedDailyStudentIds.size > 0) {
      const chosen = dailyStudents.filter((s) => selectedDailyStudentIds.has(s.id));
      if (chosen.length > 0) return chosen;
    }
    return dailyStudents;
  }, [dailyStudents, selectedDailyStudentIds]);

  const buildDailyDataset = () => {
    const sessionTitle = dailyExamType ? formatDailyGradeLabel(dailyExamType) : 'Nilai Harian';
    return {
      headers: [
        'No',
        'NIS',
        'NISN',
        'Nama Siswa',
        sessionTitle,
        'Rata-rata Harian',
        'Status KKM (75)',
        'Catatan',
      ],
      rows: exportDailyStudents.map((st, idx) => {
        const row = dailyDraft[st.id] ?? { score: '', note: '', marker: 'neutral' };
        const numScore = row.score.trim() === '' ? null : Number(row.score);
        const avgStat = dailyStudentAverages.get(st.id);
        const statusText =
          numScore === null ? 'Belum diisi' : numScore >= 75 ? 'Tuntas' : 'Remedial';
        return [
          idx + 1,
          st.nis,
          st.nisn || '-',
          st.name,
          numScore !== null ? numScore : '-',
          avgStat ? Number(avgStat.avg.toFixed(1)) : '-',
          statusText,
          row.note || '-',
        ];
      }),
    };
  };

  const handleCopyDailyAverageToExam = () => {
    if (!dailyClass || !dailySubject || !copyTargetExamType) {
      onToast('error', 'Pilih Kelas, Mata Pelajaran, dan Jenis Ujian tujuan terlebih dahulu.');
      return;
    }
    if (!canEditDaily) {
      onToast('error', 'Anda tidak memiliki izin menyalin nilai pada kelas/mapel ini.');
      return;
    }
    const candidates = dailyStudents.filter((st) => dailyStudentAverages.has(st.id));
    if (candidates.length === 0) {
      onToast('error', 'Belum ada nilai harian tersimpan untuk disalin rata-ratanya.');
      return;
    }

    onConfirm({
      title: `Salin Rata-rata Harian ke ${copyTargetExamType}?`,
      description: `Rata-rata nilai harian dari ${savedDailySessions.length} sesi (${candidates.length} siswa) untuk ${dailySubject} · Kelas ${dailyClass} akan disalin ke kolom "${copyTargetExamType}". Lanjutkan?`,
      confirmLabel: `Salin ke ${copyTargetExamType}`,
      onConfirm: () => {
        const now = new Date().toISOString();
        const payload: GradeEntry[] = candidates.map((st) => {
          const stat = dailyStudentAverages.get(st.id)!;
          const roundedAvg = Math.max(0, Math.min(100, Number(stat.avg.toFixed(1))));
          const existing = findPeriodGrade(dailyClass, dailySubject, copyTargetExamType, st.id);
          return {
            id:
              existing?.id ||
              makeGradeId(
                session.academicYear,
                session.semester,
                dailyClass,
                dailySubject,
                copyTargetExamType,
                st.id
              ),
            className: dailyClass,
            subject: dailySubject,
            examType: copyTargetExamType,
            studentId: st.id,
            score: roundedAvg,
            note:
              existing?.note ||
              `Rata-rata ${stat.count} nilai harian`,
            marker:
              existing && existing.marker !== 'neutral'
                ? existing.marker
                : roundedAvg >= 75
                ? 'green'
                : 'yellow',
            academicYear: session.academicYear,
            semester: session.semester,
            updatedAt: now,
          };
        });
        onUpsertGradesBatch(payload);
        onToast(
          'success',
          `Rata-rata nilai harian (${payload.length} siswa) berhasil disalin ke ${copyTargetExamType}.`
        );
      },
    });
  };

  // =========================================================================
  // SUB-MENU 2: INPUT NILAI PER JENIS UJIAN
  // =========================================================================
  const hasExamSelection = Boolean(selectedClass && selectedSubject && selectedExamType);
  const canEditExam = Boolean(
    hasExamSelection && roleScope.canWriteGradeFor(selectedClass, selectedSubject)
  );

  const assignedExamTeachers = useMemo(
    () =>
      selectedClass
        ? findTeachersForClassAndSubject(teachers, selectedClass, selectedSubject)
        : [],
    [teachers, selectedClass, selectedSubject]
  );

  const examColumnInfo = useMemo(
    () =>
      resolveGradeMatrixColumns({
        gradeMatrices,
        grades,
        settings,
        academicYear: session.academicYear,
        semester: session.semester,
        className: selectedClass,
        subject: selectedSubject,
        viewerEmail: session.email,
        preferredOwnerEmails: assignedExamTeachers.map((t) => t.email),
      }),
    [
      gradeMatrices,
      grades,
      settings,
      session.academicYear,
      session.semester,
      selectedClass,
      selectedSubject,
      session.email,
      assignedExamTeachers,
    ]
  );
  const examTypeOptions = examColumnInfo.examTypes;

  useEffect(() => {
    if (selectedExamType && examTypeOptions.length > 0 && !examTypeOptions.includes(selectedExamType)) {
      setSelectedExamType('');
    }
  }, [examTypeOptions, selectedExamType]);

  const studentsInClass = useMemo(() => {
    if (!selectedClass) return [];
    const baseStudents = getStudentsForClass(
      students,
      selectedClass,
      settings.specialClassMemberships
    );
    const baseIdSet = new Set(baseStudents.map((s) => s.id));
    const historicalIds = new Set(
      grades
        .filter(
          (g) =>
            g.academicYear === session.academicYear &&
            g.semester === session.semester &&
            g.className === selectedClass
        )
        .map((g) => g.studentId)
    );
    return students
      .filter((s) => baseIdSet.has(s.id) || historicalIds.has(s.id))
      .sort(compareStudentsByClassAndAbsent);
  }, [
    students,
    grades,
    session.academicYear,
    session.semester,
    selectedClass,
    settings.specialClassMemberships,
  ]);

  useEffect(() => {
    const next: Record<string, { score: string; note: string; marker: GradeRowMarker }> = {};
    studentsInClass.forEach((st) => {
      const found = findPeriodGrade(selectedClass, selectedSubject, selectedExamType, st.id);
      next[st.id] = {
        score: found && found.score !== null ? String(found.score) : '',
        note: found?.note ?? '',
        marker: found?.marker ?? 'neutral',
      };
    });
    setDraftScores(next);
    setExamDirty(false);
  }, [
    studentsInClass,
    grades,
    session.academicYear,
    session.semester,
    selectedClass,
    selectedSubject,
    selectedExamType,
  ]);

  const liveAverage = useMemo(() => {
    const vals: number[] = [];
    studentsInClass.forEach((st) => {
      const raw = draftScores[st.id]?.score;
      if (raw !== undefined && raw.trim() !== '') {
        const num = Number(raw);
        if (!Number.isNaN(num)) vals.push(num);
      }
    });
    if (vals.length === 0) return null;
    return vals.reduce((a, b) => a + b, 0) / vals.length;
  }, [studentsInClass, draftScores]);

  const handleScoreChange = (studentId: string, val: string) => {
    if (val === '') {
      setDraftScores((prev) => ({
        ...prev,
        [studentId]: { ...(prev[studentId] || { note: '', marker: 'neutral' }), score: '' },
      }));
      setExamDirty(true);
      return;
    }
    const num = Number(val);
    if (Number.isNaN(num)) return;
    const clamped = Math.max(0, Math.min(100, num));
    setDraftScores((prev) => ({
      ...prev,
      [studentId]: {
        ...(prev[studentId] || { note: '', marker: 'neutral' }),
        score: String(clamped),
      },
    }));
    setExamDirty(true);
  };

  const handleAutoKkm75 = () => {
    const targetStudents =
      selectedExamStudentIds.size > 0
        ? studentsInClass.filter((st) => selectedExamStudentIds.has(st.id))
        : studentsInClass;
    const adjusted = targetStudents.reduce((acc, st) => {
      const current = draftScores[st.id];
      const raw = current?.score ?? '';
      const num = raw.trim() === '' ? null : Number(raw);
      return num === null || (!Number.isNaN(num) && num < 75) ? acc + 1 : acc;
    }, 0);
    if (adjusted === 0) {
      onToast('info', 'Semua nilai siswa pada daftar ini sudah mencapai KKM 75.');
      return;
    }
    setDraftScores((prev) => {
      const next = { ...prev };
      targetStudents.forEach((st) => {
        const current = next[st.id] ?? { score: '', note: '', marker: 'neutral' as GradeRowMarker };
        const num = current.score.trim() === '' ? null : Number(current.score);
        if (num === null || (!Number.isNaN(num) && num < 75)) {
          next[st.id] = {
            ...current,
            score: '75',
            marker:
              current.marker === 'neutral' ||
              current.marker === 'red' ||
              current.marker === 'yellow'
                ? 'green'
                : current.marker,
          };
        }
      });
      return next;
    });
    setExamDirty(true);
    onToast(
      'success',
      `${adjusted} nilai siswa langsung diisi KKM 75. Klik "Simpan Nilai" untuk menyimpan.`
    );
  };

  const handleSaveExamGrades = () => {
    if (!selectedClass || !selectedSubject || !selectedExamType) {
      onToast('error', 'Pilih Kelas, Mata Pelajaran, dan Jenis Ujian terlebih dahulu.');
      return;
    }
    if (!canEditExam) {
      onToast('error', 'Anda tidak memiliki izin mengubah nilai ujian pada kelas/mapel ini.');
      return;
    }

    const now = new Date().toISOString();
    const payload: GradeEntry[] = studentsInClass.map((st) => {
      const row = draftScores[st.id] ?? { score: '', note: '', marker: 'neutral' };
      const parsed = row.score.trim() === '' ? null : Math.max(0, Math.min(100, Number(row.score)));
      return {
        id: makeGradeId(
          session.academicYear,
          session.semester,
          selectedClass,
          selectedSubject,
          selectedExamType,
          st.id
        ),
        className: selectedClass,
        subject: selectedSubject,
        examType: selectedExamType,
        studentId: st.id,
        score: parsed !== null && !Number.isNaN(parsed) ? parsed : null,
        note: row.note.trim(),
        marker: row.marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      };
    });

    onUpsertGradesBatch(payload);
    setExamDirty(false);
    onToast(
      'success',
      `Nilai ${selectedExamType} (${selectedSubject} · ${selectedClass}) berhasil disimpan.`
    );
  };

  const handleDownloadGradeTemplate = () => {
    const rows: (string | number)[][] =
      studentsInClass.length > 0
        ? studentsInClass.map((st, idx) => {
            const rawScore = (draftScores[st.id]?.score ?? '').trim();
            const parsedScore = rawScore === '' ? '' : Number(rawScore);
            return [
              idx + 1,
              st.nis,
              st.nisn || '',
              st.name,
              parsedScore !== '' && !Number.isNaN(parsedScore) ? parsedScore : '',
              draftScores[st.id]?.note ?? '',
            ];
          })
        : [
            [1, '25001', '0091234501', 'Contoh Siswa 1', 88, 'Sangat baik'],
            [2, '25002', '0091234502', 'Contoh Siswa 2', 76, ''],
          ];

    downloadStyledGradeTemplateXlsx({
      sheetName: `Template ${selectedExamType || 'Nilai'}`,
      headers: ['No', 'NIS', 'NISN', 'Nama Siswa', 'Nilai (0-100)', 'Catatan'],
      rows,
      colWidths: [6, 14, 16, 30, 16, 28],
      filename: `Template_Nilai_${sanitizeGradeFilePart(selectedClass || 'Kelas')}_${sanitizeGradeFilePart(selectedExamType || 'Ujian')}.xlsx`,
      guideRows: [
        ['Panduan Impor Nilai Ujian', ''],
        ['Kelas', selectedClass || '-'],
        ['Mata Pelajaran', selectedSubject || '-'],
        ['Jenis Ujian', selectedExamType || '-'],
        ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
        ['Aturan Pengisian', 'Isi kolom "Nilai (0-100)" dengan angka 0 s.d. 100 (boleh desimal, mis. 85.5 atau 85,5).'],
        ['Kolom Identitas', 'Jangan ubah kolom NIS / NISN / Nama Siswa agar pencocokan data siswa akurat.'],
        ['Sel Kosong', 'Baris yang kolom nilainya dikosongkan tidak akan mengubah/menghapus nilai yang sudah ada.'],
      ],
    });
    onToast('success', 'Template Excel (.xlsx) Nilai berhasil diunduh.');
  };

  const applyImportedGradeRows = (rawRows: unknown[][], sourceLabel?: string) => {
    if (!canEditExam) {
      onToast('error', 'Anda tidak memiliki izin mengimpor nilai pada kelas/mapel ini.');
      return;
    }
    const { items, skippedInvalid } = parseSingleScoreImportRows(rawRows, studentsInClass);
    if (items.length === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format angka nilai tidak valid. Pastikan nilai berupa angka 0–100 dan NIS/Nama sesuai siswa kelas ini.'
          : 'Tidak ada baris nilai yang cocok dengan NIS/NISN/Nama siswa di kelas ini.'
      );
      return;
    }

    const now = new Date().toISOString();
    const dedupMap = new Map<string, GradeEntry>();
    items.forEach(({ student, score, note }) => {
      const existing = findPeriodGrade(selectedClass, selectedSubject, selectedExamType, student.id);
      const marker: GradeRowMarker = score >= 75 ? 'green' : 'yellow';
      dedupMap.set(student.id, {
        id:
          existing?.id ||
          makeGradeId(
            session.academicYear,
            session.semester,
            selectedClass,
            selectedSubject,
            selectedExamType,
            student.id
          ),
        className: selectedClass,
        subject: selectedSubject,
        examType: selectedExamType,
        studentId: student.id,
        score,
        note: note || existing?.note || '',
        marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      });
    });
    const updates = Array.from(dedupMap.values());

    onConfirm({
      title: 'Simpan Data Impor Nilai?',
      description: `Ditemukan ${updates.length} nilai siswa${sourceLabel ? ` dari ${sourceLabel}` : ''} untuk ${selectedExamType} (${selectedSubject} · Kelas ${selectedClass}). Apakah Anda ingin menyimpan nilai impor ini sekarang?`,
      confirmLabel: 'Ya, Simpan Nilai',
      onConfirm: () => {
        onUpsertGradesBatch(updates);
        setExamDirty(false);
        setShowImportBox(false);
        setPasteText('');
        onToast('success', `${updates.length} nilai siswa berhasil diimpor & disimpan.`);
      },
      onCancel: () => {
        onToast('info', 'Impor nilai siswa dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportPasteGrades = () => {
    const matrix = parsePasteTextToMatrix(pasteText);
    if (matrix.length === 0) {
      onToast('error', 'Tempelkan baris nilai dari Excel/CSV terlebih dahulu.');
      return;
    }
    applyImportedGradeRows(matrix);
  };

  const handleImportGradeFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const first = wb.SheetNames[0];
      if (!first) return;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[first], {
        header: 1,
        defval: '',
      });
      applyImportedGradeRows(rows, `file "${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const toggleSelectExamStudent = (id: string) => {
    setSelectedExamStudentIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllExamStudents = () => {
    if (
      studentsInClass.length > 0 &&
      studentsInClass.every((s) => selectedExamStudentIds.has(s.id))
    ) {
      setSelectedExamStudentIds(new Set());
    } else {
      setSelectedExamStudentIds(new Set(studentsInClass.map((s) => s.id)));
    }
  };

  const handleClearExamGrades = (studentIds: string[], label: string) => {
    if (!canEditExam) {
      onToast('error', 'Anda tidak memiliki izin menghapus nilai ujian pada kelas/mapel ini.');
      return;
    }
    if (studentIds.length === 0) return;
    onConfirm({
      title: 'Kosongkan / Hapus Nilai Ujian',
      description: `Hapus nilai ${selectedExamType} (${selectedSubject}) untuk ${label}?`,
      confirmLabel: 'Hapus Nilai',
      danger: true,
      onConfirm: () => {
        const now = new Date().toISOString();
        const payload: GradeEntry[] = studentIds.map((studentId) => ({
          id: makeGradeId(
            session.academicYear,
            session.semester,
            selectedClass,
            selectedSubject,
            selectedExamType,
            studentId
          ),
          className: selectedClass,
          subject: selectedSubject,
          examType: selectedExamType,
          studentId,
          score: null,
          note: '',
          marker: 'neutral',
          academicYear: session.academicYear,
          semester: session.semester,
          updatedAt: now,
        }));
        onUpsertGradesBatch(payload);
        setExamDirty(false);
        setSelectedExamStudentIds((prev) => {
          const next = new Set(prev);
          studentIds.forEach((id) => next.delete(id));
          return next;
        });
        onToast('success', `Nilai ${selectedExamType} untuk ${label} berhasil dikosongkan.`);
      },
    });
  };

  const exportExamStudents = useMemo(() => {
    if (selectedExamStudentIds.size > 0) {
      const chosen = studentsInClass.filter((s) => selectedExamStudentIds.has(s.id));
      if (chosen.length > 0) return chosen;
    }
    return studentsInClass;
  }, [studentsInClass, selectedExamStudentIds]);

  const buildExamDataset = () => ({
    headers: ['No', 'NIS', 'NISN', 'Nama Siswa', `Nilai ${selectedExamType}`, 'Status KKM (75)', 'Catatan'],
    rows: exportExamStudents.map((st, idx) => {
      const row = draftScores[st.id] ?? { score: '', note: '', marker: 'neutral' };
      const numScore = row.score.trim() === '' ? null : Number(row.score);
      const statusText =
        numScore === null ? 'Belum diisi' : numScore >= 75 ? 'Tuntas' : 'Remedial';
      return [
        idx + 1,
        st.nis,
        st.nisn || '-',
        st.name,
        numScore !== null ? numScore : '-',
        statusText,
        row.note || '-',
      ];
    }),
  });

  // =========================================================================
  // SUB-MENU 3: RIWAYAT MATRIKS NILAI PER KELAS
  // =========================================================================
  const hasMatrixSelection = Boolean(matrixClass && matrixSubject);
  const canEditMatrix = Boolean(
    hasMatrixSelection && roleScope.canWriteGradeFor(matrixClass, matrixSubject)
  );

  const assignedMatrixTeachers = useMemo(
    () =>
      matrixClass
        ? findTeachersForClassAndSubject(teachers, matrixClass, matrixSubject)
        : [],
    [teachers, matrixClass, matrixSubject]
  );

  const matrixColumnInfo = useMemo(
    () =>
      resolveGradeMatrixColumns({
        gradeMatrices,
        grades,
        settings,
        academicYear: session.academicYear,
        semester: session.semester,
        className: matrixClass,
        subject: matrixSubject,
        viewerEmail: session.email,
        preferredOwnerEmails: assignedMatrixTeachers.map((t) => t.email),
      }),
    [
      gradeMatrices,
      grades,
      settings,
      session.academicYear,
      session.semester,
      matrixClass,
      matrixSubject,
      session.email,
      assignedMatrixTeachers,
    ]
  );
  const activeMatrixExamTypes = matrixColumnInfo.examTypes;

  const savedMatricesSummary = useMemo(() => {
    const allowedClsSet =
      roleScope.allowedClasses !== null ? new Set(roleScope.allowedClasses) : null;
    const sessionEmailLower = (session.email || '').trim().toLowerCase();
    return gradeMatrices
      .filter((m) => {
        if (m.academicYear !== session.academicYear || m.semester !== session.semester) {
          return false;
        }
        if (caps.isAdmin || caps.isPrincipal) return true;
        if (allowedClsSet && !allowedClsSet.has(m.className)) return false;
        if (caps.isWaliKelas && roleScope.homeroomClasses.includes(m.className)) return true;
        if (m.ownerEmail.trim().toLowerCase() === sessionEmailLower) return true;
        return roleScope.canWriteGradeFor(m.className, m.subject);
      })
      .map((m) => {
        const subjLower = m.subject.trim().toLowerCase();
        const examSet = new Set(m.examTypes);
        const filledCount = grades.filter(
          (g) =>
            g.academicYear === m.academicYear &&
            g.semester === m.semester &&
            g.className === m.className &&
            g.subject.trim().toLowerCase() === subjLower &&
            examSet.has(g.examType) &&
            g.score !== null
        ).length;
        return {
          ...m,
          filledCount,
        };
      })
      .sort(
        (a, b) =>
          compareClassNames(a.className, b.className) ||
          a.subject.localeCompare(b.subject) ||
          (b.updatedAt || '').localeCompare(a.updatedAt || '')
      );
  }, [
    gradeMatrices,
    grades,
    session.academicYear,
    session.semester,
    session.email,
    caps.isAdmin,
    caps.isPrincipal,
    caps.isWaliKelas,
    roleScope,
  ]);

  const otherMatricesForCopy = useMemo(() => {
    const curSubjLower = matrixSubject.trim().toLowerCase();
    return savedMatricesSummary.filter(
      (m) => !(m.className === matrixClass && m.subject.trim().toLowerCase() === curSubjLower)
    );
  }, [savedMatricesSummary, matrixClass, matrixSubject]);

  useEffect(() => {
    setEditingColName(null);
    setEditingColValue('');
    setNewColumnName('');
  }, [matrixClass, matrixSubject, session.academicYear, session.semester]);

  const matrixStudents = useMemo(() => {
    if (!matrixClass) return [];
    const baseStudents = getStudentsForClass(
      students,
      matrixClass,
      settings.specialClassMemberships
    );
    const baseIdSet = new Set(baseStudents.map((s) => s.id));
    const historicalIds = new Set(
      grades
        .filter(
          (g) =>
            g.academicYear === session.academicYear &&
            g.semester === session.semester &&
            g.className === matrixClass
        )
        .map((g) => g.studentId)
    );
    return students
      .filter((s) => baseIdSet.has(s.id) || historicalIds.has(s.id))
      .sort(compareStudentsByClassAndAbsent);
  }, [
    students,
    grades,
    session.academicYear,
    session.semester,
    matrixClass,
    settings.specialClassMemberships,
  ]);

  useEffect(() => {
    const contextKey = `${session.academicYear}::${session.semester}::${matrixClass}::${matrixSubject}`;
    const isNewContext = prevMatrixContextRef.current !== contextKey;
    prevMatrixContextRef.current = contextKey;

    if (isNewContext || !matrixDirty) {
      const initial: Record<string, string> = {};
      matrixStudents.forEach((st) => {
        activeMatrixExamTypes.forEach((ex) => {
          const found = findPeriodGrade(matrixClass, matrixSubject, ex, st.id);
          initial[`${st.id}__${ex}`] = found && found.score !== null ? String(found.score) : '';
        });
      });
      setMatrixDraft(initial);
      setMatrixDirty(false);
    } else {
      setMatrixDraft((prev) => {
        const next = { ...prev };
        matrixStudents.forEach((st) => {
          activeMatrixExamTypes.forEach((ex) => {
            const k = `${st.id}__${ex}`;
            if (!(k in next)) {
              const found = findPeriodGrade(matrixClass, matrixSubject, ex, st.id);
              next[k] = found && found.score !== null ? String(found.score) : '';
            }
          });
        });
        return next;
      });
    }
  }, [
    matrixStudents,
    activeMatrixExamTypes,
    grades,
    session.academicYear,
    session.semester,
    matrixClass,
    matrixSubject,
    matrixDirty,
  ]);

  const handleMatrixCellChange = (studentId: string, examType: string, rawVal: string) => {
    const key = `${studentId}__${examType}`;
    if (rawVal === '') {
      setMatrixDraft((prev) => ({ ...prev, [key]: '' }));
      setMatrixDirty(true);
      return;
    }
    const num = Number(rawVal);
    if (Number.isNaN(num)) return;
    const clamped = Math.max(0, Math.min(100, num));
    setMatrixDraft((prev) => ({ ...prev, [key]: String(clamped) }));
    setMatrixDirty(true);
  };

  const getTargetMatrixOwnerEmail = (): string | undefined => {
    if (caps.isAdmin) {
      if (matrixColumnInfo.config?.ownerEmail) return matrixColumnInfo.config.ownerEmail;
      if (assignedMatrixTeachers[0]?.email) return assignedMatrixTeachers[0].email;
    }
    return undefined;
  };

  const handleAddMatrixColumn = () => {
    if (!hasMatrixSelection || !canEditMatrix) return;
    const clean = newColumnName.trim();
    if (!clean) {
      onToast('error', 'Masukkan nama kolom penilaian terlebih dahulu.');
      return;
    }
    if (clean.length > 64) {
      onToast('error', 'Nama kolom maksimal 64 karakter.');
      return;
    }
    if (activeMatrixExamTypes.some((c) => c.toLowerCase() === clean.toLowerCase())) {
      onToast('error', `Kolom "${clean}" sudah ada pada matriks kelas ${matrixClass}.`);
      return;
    }
    if (activeMatrixExamTypes.length >= 40) {
      onToast('error', 'Maksimal 40 kolom penilaian per matriks kelas.');
      return;
    }
    const nextCols = [...activeMatrixExamTypes, clean];
    const saved = onUpsertGradeMatrix({
      className: matrixClass,
      subject: matrixSubject,
      examTypes: nextCols,
      academicYear: session.academicYear,
      semester: session.semester,
      ownerEmail: getTargetMatrixOwnerEmail(),
    });
    if (saved) {
      setNewColumnName('');
      onToast('success', `Kolom "${clean}" ditambahkan ke matriks ${matrixClass} (${matrixSubject}).`);
    }
  };

  const handleMoveMatrixColumn = (idx: number, delta: -1 | 1) => {
    if (!hasMatrixSelection || !canEditMatrix) return;
    const targetIdx = idx + delta;
    if (targetIdx < 0 || targetIdx >= activeMatrixExamTypes.length) return;
    const nextCols = [...activeMatrixExamTypes];
    const [moved] = nextCols.splice(idx, 1);
    nextCols.splice(targetIdx, 0, moved);
    onUpsertGradeMatrix({
      className: matrixClass,
      subject: matrixSubject,
      examTypes: nextCols,
      academicYear: session.academicYear,
      semester: session.semester,
      ownerEmail: getTargetMatrixOwnerEmail(),
    });
  };

  const handleCommitRenameMatrixColumn = () => {
    if (!hasMatrixSelection || !canEditMatrix || !editingColName) return;
    const oldName = editingColName;
    const newName = editingColValue.trim();
    if (!newName) {
      onToast('error', 'Nama kolom tidak boleh kosong.');
      return;
    }
    if (newName === oldName) {
      setEditingColName(null);
      setEditingColValue('');
      return;
    }
    if (
      activeMatrixExamTypes.some(
        (c) => c !== oldName && c.toLowerCase() === newName.toLowerCase()
      )
    ) {
      onToast('error', `Kolom "${newName}" sudah digunakan pada matriks kelas ini.`);
      return;
    }
    const ok = onRenameGradeMatrixColumn({
      className: matrixClass,
      subject: matrixSubject,
      ownerEmail: getTargetMatrixOwnerEmail(),
      oldName,
      newName,
      examTypes: activeMatrixExamTypes,
    });
    if (ok) {
      setMatrixDraft((prev) => {
        const next: Record<string, string> = {};
        Object.entries(prev).forEach(([k, v]) => {
          const suffix = `__${oldName}`;
          if (k.endsWith(suffix)) {
            const prefix = k.slice(0, k.length - suffix.length);
            next[`${prefix}__${newName}`] = v;
          } else {
            next[k] = v;
          }
        });
        return next;
      });
      setEditingColName(null);
      setEditingColValue('');
      onToast('success', `Kolom "${oldName}" diubah menjadi "${newName}".`);
    }
  };

  const handleRemoveMatrixColumn = (colName: string) => {
    if (!hasMatrixSelection || !canEditMatrix) return;
    if (activeMatrixExamTypes.length <= 1) {
      onToast('error', 'Minimal harus ada 1 kolom penilaian pada matriks kelas.');
      return;
    }
    const nextCols = activeMatrixExamTypes.filter((c) => c !== colName);
    const subjLower = matrixSubject.trim().toLowerCase();
    const scoreCount = grades.filter(
      (g) =>
        g.academicYear === session.academicYear &&
        g.semester === session.semester &&
        g.className === matrixClass &&
        g.subject.trim().toLowerCase() === subjLower &&
        g.examType === colName &&
        g.score !== null
    ).length;

    onConfirm({
      title: `Hapus Kolom "${colName}"?`,
      description:
        scoreCount > 0
          ? `Terdapat ${scoreCount} nilai siswa tersimpan pada kolom "${colName}" di kelas ${matrixClass}. Hapus kolom ini beserta nilainya?`
          : `Hapus kolom "${colName}" dari struktur matriks kelas ${matrixClass} (${matrixSubject})?`,
      confirmLabel: scoreCount > 0 ? 'Hapus Kolom & Nilai' : 'Hapus Kolom',
      danger: true,
      onConfirm: () => {
        const ok = onDeleteGradeMatrixColumn({
          className: matrixClass,
          subject: matrixSubject,
          ownerEmail: getTargetMatrixOwnerEmail(),
          columnName: colName,
          nextExamTypes: nextCols,
          deleteScores: scoreCount > 0,
        });
        if (ok) {
          onToast('success', `Kolom "${colName}" dihapus dari matriks kelas ${matrixClass}.`);
        }
      },
    });
  };

  const handleCopyMatrixStructure = () => {
    if (!hasMatrixSelection || !canEditMatrix || !copySourceMatrixId) return;
    const src = otherMatricesForCopy.find((m) => m.id === copySourceMatrixId);
    if (!src) return;
    onConfirm({
      title: `Salin Struktur Kolom dari ${src.className}?`,
      description: `Struktur kolom kelas ${matrixClass} (${matrixSubject}) akan diganti dengan ${src.examTypes.length} kolom milik ${src.className} (${src.examTypes.join(', ')}). Nilai siswa yang sudah ada tidak terhapus.`,
      confirmLabel: 'Terapkan Struktur',
      onConfirm: () => {
        const saved = onUpsertGradeMatrix({
          className: matrixClass,
          subject: matrixSubject,
          examTypes: src.examTypes,
          academicYear: session.academicYear,
          semester: session.semester,
          ownerEmail: getTargetMatrixOwnerEmail(),
        });
        if (saved) {
          setCopySourceMatrixId('');
          onToast('success', `Struktur ${src.examTypes.length} kolom disalin dari kelas ${src.className}.`);
        }
      },
    });
  };

  const handleResetMatrixToDefault = () => {
    if (!hasMatrixSelection || !canEditMatrix || !matrixColumnInfo.config) return;
    const cfg = matrixColumnInfo.config;
    onConfirm({
      title: 'Reset Kolom ke Standar Sekolah?',
      description: `Matriks kelas ${matrixClass} (${matrixSubject}) akan kembali memakai kolom standar sekolah (${settings.masterExamTypes.join(', ')}). Nilai siswa yang sudah terinput tetap tersimpan.`,
      confirmLabel: 'Reset ke Standar',
      danger: true,
      onConfirm: () => {
        onDeleteGradeMatrix(cfg.id);
        onToast('success', `Struktur matriks ${matrixClass} dikembalikan ke standar sekolah.`);
      },
    });
  };

  const handleSaveMatrix = () => {
    if (!hasMatrixSelection) {
      onToast('error', 'Pilih Kelas dan Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (!canEditMatrix) {
      onToast('error', 'Anda tidak memiliki izin mengubah matriks nilai pada kelas/mapel ini.');
      return;
    }
    const now = new Date().toISOString();
    const payload: GradeEntry[] = [];
    matrixStudents.forEach((st) => {
      activeMatrixExamTypes.forEach((ex) => {
        const id = makeGradeId(
          session.academicYear,
          session.semester,
          matrixClass,
          matrixSubject,
          ex,
          st.id
        );
        const existing = findPeriodGrade(matrixClass, matrixSubject, ex, st.id);
        const raw = matrixDraft[`${st.id}__${ex}`] ?? '';
        const parsed = raw.trim() === '' ? null : Math.max(0, Math.min(100, Number(raw)));
        payload.push({
          id: existing?.id || id,
          className: matrixClass,
          subject: matrixSubject,
          examType: ex,
          studentId: st.id,
          score: parsed !== null && !Number.isNaN(parsed) ? parsed : null,
          note: existing?.note ?? '',
          marker: existing?.marker ?? 'neutral',
          academicYear: session.academicYear,
          semester: session.semester,
          updatedAt: now,
        });
      });
    });
    onUpsertGradesBatch(payload);
    setMatrixDirty(false);
    onToast('success', `Matriks nilai kelas ${matrixClass} (${matrixSubject}) berhasil diperbarui.`);
  };

  const handleDownloadMatrixTemplate = () => {
    if (!hasMatrixSelection) {
      onToast('error', 'Pilih Kelas dan Mata Pelajaran terlebih dahulu.');
      return;
    }
    const headers = ['No', 'NIS', 'NISN', 'Nama Siswa', ...activeMatrixExamTypes];
    const rows: (string | number)[][] =
      matrixStudents.length > 0
        ? matrixStudents.map((st, idx) => [
            idx + 1,
            st.nis,
            st.nisn || '',
            st.name,
            ...activeMatrixExamTypes.map((ex) => {
              const raw = (matrixDraft[`${st.id}__${ex}`] ?? '').trim();
              if (raw === '') return '';
              const n = Number(raw);
              return Number.isNaN(n) ? '' : n;
            }),
          ])
        : [
            [
              1,
              '25001',
              '0091234501',
              'Contoh Siswa 1',
              ...activeMatrixExamTypes.map((_, i) => (i === 0 ? 85 : 88)),
            ],
            [
              2,
              '25002',
              '0091234502',
              'Contoh Siswa 2',
              ...activeMatrixExamTypes.map(() => 80),
            ],
          ];
    const colWidths = [
      6,
      14,
      16,
      30,
      ...activeMatrixExamTypes.map((ex) => Math.max(12, Math.min(24, ex.length + 4))),
    ];

    downloadStyledGradeTemplateXlsx({
      sheetName: `Template Matriks ${matrixClass}`.slice(0, 31),
      headers,
      rows,
      colWidths,
      filename: `Template_Matriks_Nilai_${sanitizeGradeFilePart(matrixClass)}_${sanitizeGradeFilePart(matrixSubject)}.xlsx`,
      guideRows: [
        ['Panduan Impor Matriks Nilai', ''],
        ['Kelas', matrixClass],
        ['Mata Pelajaran', matrixSubject],
        ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
        ['Kolom Penilaian Aktif', activeMatrixExamTypes.join(', ')],
        ['Aturan Pengisian', 'Isi kolom nilai ujian (0–100, boleh desimal seperti 85.5 atau 85,5).'],
        ['Kolom Identitas & Header', 'Jangan mengubah nama header kolom ujian atau NIS/NISN siswa agar pemetaan nilai sesuai.'],
        ['Sel Kosong', 'Sel yang dibiarkan kosong tidak akan menimpa nilai yang sudah tersimpan sebelumnya.'],
      ],
    });
    onToast('success', `Template Excel (.xlsx) Matriks Nilai ${matrixClass} berhasil diunduh.`);
  };

  const applyImportedMatrixRows = (rawRows: unknown[][], sourceLabel?: string) => {
    if (!hasMatrixSelection) {
      onToast('error', 'Pilih Kelas dan Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (!canEditMatrix) {
      onToast('error', 'Anda tidak memiliki izin mengimpor matriks nilai pada kelas/mapel ini.');
      return;
    }
    const { items, matchedCols, skippedInvalid, noMatchingCols } = parseMatrixImportRows(
      rawRows,
      matrixStudents,
      activeMatrixExamTypes
    );
    if (noMatchingCols) {
      onToast(
        'error',
        `Header kolom penilaian tidak cocok dengan matriks kelas ini (${activeMatrixExamTypes.join(', ')}). Unduh template terbaru terlebih dahulu.`
      );
      return;
    }
    if (items.length === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format angka nilai tidak valid. Pastikan nilai berupa angka 0–100.'
          : 'Tidak ada sel nilai yang cocok dengan NIS/Nama siswa dan kolom matriks kelas ini.'
      );
      return;
    }

    const now = new Date().toISOString();
    const dedupMap = new Map<string, GradeEntry>();
    const studentSet = new Set<string>();
    items.forEach(({ student, examType, score }) => {
      studentSet.add(student.id);
      const key = `${student.id}__${examType}`;
      const existing = findPeriodGrade(matrixClass, matrixSubject, examType, student.id);
      const marker: GradeRowMarker = score >= 75 ? 'green' : 'yellow';
      dedupMap.set(key, {
        id:
          existing?.id ||
          makeGradeId(
            session.academicYear,
            session.semester,
            matrixClass,
            matrixSubject,
            examType,
            student.id
          ),
        className: matrixClass,
        subject: matrixSubject,
        examType,
        studentId: student.id,
        score,
        note: existing?.note ?? '',
        marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      });
    });
    const updates = Array.from(dedupMap.values());

    onConfirm({
      title: 'Simpan Data Impor Matriks Nilai?',
      description: `Ditemukan ${updates.length} nilai untuk ${studentSet.size} siswa pada ${matchedCols.length} kolom (${matchedCols.join(', ')})${sourceLabel ? ` dari ${sourceLabel}` : ''} untuk ${matrixSubject} · Kelas ${matrixClass}. Simpan sekarang?`,
      confirmLabel: 'Ya, Simpan Matriks',
      onConfirm: () => {
        onUpsertGradesBatch(updates);
        setMatrixDirty(false);
        setShowMatrixImportBox(false);
        setMatrixPasteText('');
        onToast(
          'success',
          `${updates.length} nilai (${studentSet.size} siswa) berhasil diimpor ke matriks ${matrixClass}.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor matriks nilai dibatalkan, data belum disimpan.');
      },
    });
  };

  const handleImportMatrixPaste = () => {
    const matrix = parsePasteTextToMatrix(matrixPasteText);
    if (matrix.length === 0) {
      onToast('error', 'Tempelkan baris nilai matriks dari Excel/CSV terlebih dahulu.');
      return;
    }
    applyImportedMatrixRows(matrix);
  };

  const handleImportMatrixFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const first = wb.SheetNames[0];
      if (!first) return;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[first], {
        header: 1,
        defval: '',
      });
      applyImportedMatrixRows(rows, `file "${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (matrixFileInputRef.current) matrixFileInputRef.current.value = '';
    }
  };

  const toggleSelectMatrix = (id: string) => {
    setSelectedMatrixIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllMatrix = () => {
    if (
      matrixStudents.length > 0 &&
      matrixStudents.every((s) => selectedMatrixIds.has(s.id))
    ) {
      setSelectedMatrixIds(new Set());
    } else {
      setSelectedMatrixIds(new Set(matrixStudents.map((s) => s.id)));
    }
  };

  const handleDeleteMatrixSelected = () => {
    if (!canEditMatrix) {
      onToast('error', 'Anda tidak memiliki izin menghapus nilai matriks pada kelas/mapel ini.');
      return;
    }
    if (selectedMatrixIds.size === 0) return;
    const count = selectedMatrixIds.size;
    onConfirm({
      title: 'Hapus Semua Nilai Siswa Terpilih',
      description: `Hapus seluruh nilai mata pelajaran ${matrixSubject} untuk ${count} siswa terpilih di kelas ${matrixClass}?`,
      confirmLabel: `Hapus Nilai (${count})`,
      danger: true,
      onConfirm: () => {
        onDeleteGradesForStudents(Array.from(selectedMatrixIds), matrixClass, matrixSubject);
        setSelectedMatrixIds(new Set());
        onToast('success', `Nilai ${matrixSubject} untuk ${count} siswa berhasil dihapus.`);
      },
    });
  };

  const exportMatrixStudents = useMemo(() => {
    if (selectedMatrixIds.size > 0) {
      const chosen = matrixStudents.filter((s) => selectedMatrixIds.has(s.id));
      if (chosen.length > 0) return chosen;
    }
    return matrixStudents;
  }, [matrixStudents, selectedMatrixIds]);

  const buildMatrixDataset = () => ({
    headers: ['No', 'NIS', 'NISN', 'Nama Siswa', ...activeMatrixExamTypes, 'Rata-rata', 'Status'],
    rows: exportMatrixStudents.map((st, idx) => {
      const numericVals: number[] = [];
      const examCells = activeMatrixExamTypes.map((ex) => {
        const raw = matrixDraft[`${st.id}__${ex}`] ?? '';
        if (raw.trim() !== '') {
          const num = Number(raw);
          if (!Number.isNaN(num)) {
            numericVals.push(num);
            return num;
          }
        }
        return '-';
      });
      const avg =
        numericVals.length > 0
          ? numericVals.reduce((a, b) => a + b, 0) / numericVals.length
          : null;
      const statusLabel =
        avg === null ? 'Belum ada nilai' : avg >= 75 ? 'Tuntas' : 'Remedial';
      return [
        idx + 1,
        st.nis,
        st.nisn || '-',
        st.name,
        ...examCells,
        avg !== null ? Number(avg.toFixed(1)) : '-',
        statusLabel,
      ];
    }),
  });

  // =========================================================================
  // IMPOR & TEMPLATE BANYAK KELAS SEKALIGUS
  // =========================================================================
  const multiEditableClasses = useMemo(() => {
    if (!caps.canWriteGrades) return [];
    if (!multiSubject) return classOptions;
    return classOptions.filter((cls) => roleScope.canWriteGradeFor(cls, multiSubject));
  }, [caps.canWriteGrades, classOptions, multiSubject, roleScope]);

  const multiActiveSelectedClasses = useMemo(
    () => multiSelectedClasses.filter((cls) => multiEditableClasses.includes(cls)),
    [multiSelectedClasses, multiEditableClasses]
  );

  const multiStudentsByClass = useMemo(() => {
    const map = new Map<string, Student[]>();
    classOptions.forEach((cls) => {
      const list = getStudentsForClass(
        students,
        cls,
        settings.specialClassMemberships
      ).sort(compareStudentsByClassAndAbsent);
      map.set(cls, list);
    });
    return map;
  }, [classOptions, students, settings.specialClassMemberships]);

  const multiMatrixColumnsByClass = useMemo(() => {
    const map = new Map<string, string[]>();
    multiEditableClasses.forEach((cls) => {
      const assigned = findTeachersForClassAndSubject(teachers, cls, multiSubject);
      const info = resolveGradeMatrixColumns({
        gradeMatrices,
        grades,
        settings,
        academicYear: session.academicYear,
        semester: session.semester,
        className: cls,
        subject: multiSubject,
        viewerEmail: session.email,
        preferredOwnerEmails: assigned.map((t) => t.email),
      });
      map.set(cls, info.examTypes);
    });
    return map;
  }, [
    multiEditableClasses,
    teachers,
    multiSubject,
    gradeMatrices,
    grades,
    settings,
    session.academicYear,
    session.semester,
    session.email,
  ]);

  const multiExamTypeOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    settings.masterExamTypes.forEach((ex) => {
      if (ex && !seen.has(ex)) {
        seen.add(ex);
        list.push(ex);
      }
    });
    multiActiveSelectedClasses.forEach((cls) => {
      (multiMatrixColumnsByClass.get(cls) || []).forEach((ex) => {
        if (ex && !seen.has(ex)) {
          seen.add(ex);
          list.push(ex);
        }
      });
    });
    return list;
  }, [settings.masterExamTypes, multiActiveSelectedClasses, multiMatrixColumnsByClass]);

  const multiUnionMatrixExamTypes = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    multiActiveSelectedClasses.forEach((cls) => {
      (multiMatrixColumnsByClass.get(cls) || settings.masterExamTypes).forEach((ex) => {
        if (ex && !seen.has(ex)) {
          seen.add(ex);
          list.push(ex);
        }
      });
    });
    return list.length > 0 ? list : settings.masterExamTypes;
  }, [multiActiveSelectedClasses, multiMatrixColumnsByClass, settings.masterExamTypes]);

  const openMultiClassImportModal = (preferredMode?: GradesSubMenu) => {
    const nextMode = preferredMode || activeSubMenu;
    const candidateSubject =
      (nextMode === 'daily'
        ? dailySubject
        : nextMode === 'matrix'
        ? matrixSubject
        : selectedSubject) ||
      selectedSubject ||
      dailySubject ||
      matrixSubject ||
      subjectOptions[0] ||
      '';
    const nextEditable = candidateSubject
      ? classOptions.filter((cls) => roleScope.canWriteGradeFor(cls, candidateSubject))
      : classOptions;

    setMultiMode(nextMode);
    setMultiSubject(candidateSubject);
    setMultiSelectedClasses(nextEditable.length > 0 ? nextEditable : classOptions);
    setMultiExamType(selectedExamType || settings.masterExamTypes[0] || '');
    setMultiDailyDate(dailyDate || getTodayISO());
    setMultiDailyLabel(dailyLabel || '');
    setMultiPasteText('');
    setMultiImportOpen(true);
  };

  const handleMultiSubjectChange = (nextSubj: string) => {
    setMultiSubject(nextSubj);
    const nextEditable = nextSubj
      ? classOptions.filter((cls) => roleScope.canWriteGradeFor(cls, nextSubj))
      : classOptions;
    setMultiSelectedClasses(nextEditable);
  };

  const toggleMultiClassItem = (cls: string) => {
    setMultiSelectedClasses((prev) =>
      prev.includes(cls) ? prev.filter((c) => c !== cls) : [...prev, cls]
    );
  };

  const handleDownloadMultiClassTemplate = () => {
    if (!multiSubject) {
      onToast('error', 'Pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (multiActiveSelectedClasses.length === 0) {
      onToast('error', 'Pilih minimal 1 kelas yang akan diikutsertakan di template.');
      return;
    }
    if (multiMode === 'exam' && !multiExamType) {
      onToast('error', 'Pilih Jenis Ujian terlebih dahulu.');
      return;
    }
    if (multiMode === 'daily' && !multiDailyDate) {
      onToast('error', 'Pilih Tanggal nilai harian terlebih dahulu.');
      return;
    }

    const dailyExamKey =
      multiMode === 'daily' ? makeDailyGradeExamType(multiDailyDate, multiDailyLabel) : '';
    const classesSummary = multiActiveSelectedClasses.join(', ');

    if (multiMode === 'matrix') {
      const headers = ['No', 'Kelas', 'NIS', 'NISN', 'Nama Siswa', ...multiUnionMatrixExamTypes];
      const rows: (string | number)[][] = [];
      let rowNo = 1;
      multiActiveSelectedClasses.forEach((cls) => {
        const pool = multiStudentsByClass.get(cls) || [];
        const clsCols = new Set(multiMatrixColumnsByClass.get(cls) || multiUnionMatrixExamTypes);
        pool.forEach((st) => {
          rows.push([
            rowNo++,
            cls,
            st.nis,
            st.nisn || '',
            st.name,
            ...multiUnionMatrixExamTypes.map((ex) => {
              if (!clsCols.has(ex)) return '';
              const found = findPeriodGrade(cls, multiSubject, ex, st.id);
              return found && found.score !== null ? found.score : '';
            }),
          ]);
        });
      });

      const finalRows =
        rows.length > 0
          ? rows
          : [
              [
                1,
                multiActiveSelectedClasses[0] || 'X-A',
                '25001',
                '0091234501',
                'Contoh Siswa',
                ...multiUnionMatrixExamTypes.map(() => 85),
              ],
            ];
      const colWidths = [
        6,
        12,
        14,
        16,
        30,
        ...multiUnionMatrixExamTypes.map((ex) => Math.max(12, Math.min(24, ex.length + 4))),
      ];

      downloadStyledGradeTemplateXlsx({
        sheetName: 'Semua Kelas',
        headers,
        rows: finalRows,
        colWidths,
        filename: `Template_Matriks_Multi_Kelas_${sanitizeGradeFilePart(multiSubject)}_${multiActiveSelectedClasses.length}Kelas.xlsx`,
        guideRows: [
          ['Panduan Impor Matriks Banyak Kelas', ''],
          ['Mata Pelajaran', multiSubject],
          ['Daftar Kelas', classesSummary],
          ['Kolom Penilaian', multiUnionMatrixExamTypes.join(', ')],
          ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
          ['Format Workbook', 'Bisa langsung isi di sheet "Semua Kelas", atau gunakan file Excel multi-sheet dengan nama tab sesuai nama kelas.'],
          ['Sel Kosong', 'Sel yang kosong tidak akan menimpa nilai siswa yang sudah ada sebelumnya.'],
        ],
      });
      onToast(
        'success',
        `Template Matriks untuk ${multiActiveSelectedClasses.length} kelas berhasil diunduh.`
      );
      return;
    }

    const targetExamKey = multiMode === 'daily' ? dailyExamKey : multiExamType;
    const headers = ['No', 'Kelas', 'NIS', 'NISN', 'Nama Siswa', 'Nilai (0-100)', 'Catatan'];
    const rows: (string | number)[][] = [];
    let rowNo = 1;
    multiActiveSelectedClasses.forEach((cls) => {
      const pool = multiStudentsByClass.get(cls) || [];
      pool.forEach((st) => {
        const found = targetExamKey ? findPeriodGrade(cls, multiSubject, targetExamKey, st.id) : undefined;
        rows.push([
          rowNo++,
          cls,
          st.nis,
          st.nisn || '',
          st.name,
          found && found.score !== null ? found.score : '',
          found?.note ?? '',
        ]);
      });
    });

    const finalRows =
      rows.length > 0
        ? rows
        : [
            [
              1,
              multiActiveSelectedClasses[0] || 'X-A',
              '25001',
              '0091234501',
              'Contoh Siswa',
              86,
              'Baik',
            ],
          ];

    const modeTag =
      multiMode === 'daily'
        ? `Harian_${multiDailyDate}`
        : sanitizeGradeFilePart(multiExamType || 'Ujian');

    downloadStyledGradeTemplateXlsx({
      sheetName: 'Semua Kelas',
      headers,
      rows: finalRows,
      colWidths: [6, 12, 14, 16, 30, 16, 28],
      filename: `Template_Nilai_Multi_Kelas_${sanitizeGradeFilePart(multiSubject)}_${modeTag}_${multiActiveSelectedClasses.length}Kelas.xlsx`,
      guideRows: [
        ['Panduan Impor Nilai Banyak Kelas', ''],
        ['Mata Pelajaran', multiSubject],
        ['Mode Penilaian', multiMode === 'daily' ? `Nilai Harian (${formatDailyGradeLabel(dailyExamKey)})` : `Ujian (${multiExamType})`],
        ['Daftar Kelas', classesSummary],
        ['Tahun Ajaran / Semester', `${session.academicYear} · Semester ${session.semester}`],
        ['Format Workbook', 'Bisa langsung isi di sheet "Semua Kelas" (kolom Kelas + NIS/NISN/Nama + Nilai), atau gunakan file Excel multi-sheet per nama kelas.'],
        ['Sel Kosong', 'Baris yang kolom nilainya dikosongkan tidak akan mengubah nilai yang sudah ada.'],
      ],
    });
    onToast(
      'success',
      `Template Nilai untuk ${multiActiveSelectedClasses.length} kelas berhasil diunduh.`
    );
  };

  const applyMultiClassImportSheets = (
    sheets: { sheetName: string; rows: unknown[][] }[],
    sourceLabel?: string
  ) => {
    if (!multiSubject) {
      onToast('error', 'Pilih Mata Pelajaran terlebih dahulu.');
      return;
    }
    if (multiEditableClasses.length === 0) {
      onToast('error', 'Anda tidak memiliki kelas yang dapat diedit pada mata pelajaran ini.');
      return;
    }
    if (multiMode === 'exam' && !multiExamType) {
      onToast('error', 'Pilih Jenis Ujian terlebih dahulu.');
      return;
    }
    if (multiMode === 'daily' && !multiDailyDate) {
      onToast('error', 'Pilih Tanggal nilai harian terlebih dahulu.');
      return;
    }

    const preferredClasses =
      multiActiveSelectedClasses.length > 0 ? multiActiveSelectedClasses : multiEditableClasses;
    const now = new Date().toISOString();

    if (multiMode === 'matrix') {
      const { items, matchedCols, skippedInvalid, skippedForbidden, noMatchingCols } =
        parseMultiClassMatrixRows({
          sheets,
          allKnownClasses: classOptions,
          allowedClasses: multiEditableClasses,
          preferredClasses,
          studentsByClass: multiStudentsByClass,
          examTypesByClass: multiMatrixColumnsByClass,
          unionExamTypes: multiUnionMatrixExamTypes,
        });

      if (noMatchingCols) {
        onToast(
          'error',
          `Header kolom penilaian tidak cocok dengan matriks kelas (${multiUnionMatrixExamTypes.join(', ')}). Unduh template banyak kelas terlebih dahulu.`
        );
        return;
      }
      if (items.length === 0) {
        onToast(
          'error',
          skippedInvalid > 0
            ? 'Format angka nilai tidak valid. Pastikan nilai berupa angka 0–100.'
            : skippedForbidden > 0
            ? 'Semua baris berasal dari kelas di luar wewenang mapel Anda.'
            : 'Tidak ada sel nilai yang cocok dengan siswa pada kelas yang Anda ampu.'
        );
        return;
      }

      const dedupMap = new Map<string, GradeEntry>();
      const countByClass = new Map<string, Set<string>>();
      items.forEach(({ className: cls, student, examType, score }) => {
        const key = `${cls}__${student.id}__${examType}`;
        const existing = findPeriodGrade(cls, multiSubject, examType, student.id);
        const marker: GradeRowMarker = score >= 75 ? 'green' : 'yellow';
        dedupMap.set(key, {
          id:
            existing?.id ||
            makeGradeId(
              session.academicYear,
              session.semester,
              cls,
              multiSubject,
              examType,
              student.id
            ),
          className: cls,
          subject: multiSubject,
          examType,
          studentId: student.id,
          score,
          note: existing?.note ?? '',
          marker,
          academicYear: session.academicYear,
          semester: session.semester,
          updatedAt: now,
        });
        if (!countByClass.has(cls)) countByClass.set(cls, new Set());
        countByClass.get(cls)!.add(student.id);
      });

      const updates = Array.from(dedupMap.values());
      const classSummary = Array.from(countByClass.entries())
        .sort(([a], [b]) => compareClassNames(a, b))
        .map(([cls, set]) => `${cls} (${set.size} siswa)`)
        .join(', ');

      onConfirm({
        title: 'Simpan Impor Matriks Banyak Kelas?',
        description: `Ditemukan ${updates.length} nilai pada ${countByClass.size} kelas (${classSummary}) untuk kolom ${matchedCols.join(', ')}${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedForbidden > 0 ? ` (${skippedForbidden} baris dari kelas di luar wewenang dilewati.)` : ''} Simpan sekarang?`,
        confirmLabel: 'Ya, Simpan Semua Kelas',
        onConfirm: () => {
          onUpsertGradesBatch(updates);
          setMatrixDirty(false);
          setMultiImportOpen(false);
          setMultiPasteText('');
          onToast(
            'success',
            `${updates.length} nilai matriks pada ${countByClass.size} kelas berhasil diimpor & disimpan.`
          );
        },
        onCancel: () => {
          onToast('info', 'Impor matriks banyak kelas dibatalkan.');
        },
      });
      return;
    }

    const targetExamKey =
      multiMode === 'daily'
        ? makeDailyGradeExamType(multiDailyDate, multiDailyLabel)
        : multiExamType;
    const modeLabel =
      multiMode === 'daily' ? formatDailyGradeLabel(targetExamKey) : multiExamType;

    const { items, skippedInvalid, skippedForbidden } = parseMultiClassSingleScoreRows({
      sheets,
      allKnownClasses: classOptions,
      allowedClasses: multiEditableClasses,
      preferredClasses,
      studentsByClass: multiStudentsByClass,
    });

    if (items.length === 0) {
      onToast(
        'error',
        skippedInvalid > 0
          ? 'Format angka nilai tidak valid. Pastikan nilai berupa angka 0–100.'
          : skippedForbidden > 0
          ? 'Semua baris berasal dari kelas di luar wewenang mapel Anda.'
          : 'Tidak ada baris nilai yang cocok dengan siswa pada kelas yang Anda ampu.'
      );
      return;
    }

    const dedupMap = new Map<string, GradeEntry>();
    const countByClass = new Map<string, number>();
    items.forEach(({ className: cls, student, score, note }) => {
      const key = `${cls}__${student.id}`;
      const existing = findPeriodGrade(cls, multiSubject, targetExamKey, student.id);
      const marker: GradeRowMarker = score >= 75 ? 'green' : 'yellow';
      dedupMap.set(key, {
        id:
          existing?.id ||
          makeGradeId(
            session.academicYear,
            session.semester,
            cls,
            multiSubject,
            targetExamKey,
            student.id
          ),
        className: cls,
        subject: multiSubject,
        examType: targetExamKey,
        studentId: student.id,
        score,
        note: note || existing?.note || '',
        marker,
        academicYear: session.academicYear,
        semester: session.semester,
        updatedAt: now,
      });
    });

    const updates = Array.from(dedupMap.values());
    updates.forEach((u) => {
      countByClass.set(u.className, (countByClass.get(u.className) || 0) + 1);
    });
    const classSummary = Array.from(countByClass.entries())
      .sort(([a], [b]) => compareClassNames(a, b))
      .map(([cls, cnt]) => `${cls}: ${cnt}`)
      .join(', ');

    onConfirm({
      title: 'Simpan Impor Nilai Banyak Kelas?',
      description: `Ditemukan ${updates.length} nilai siswa pada ${countByClass.size} kelas (${classSummary}) untuk ${modeLabel} (${multiSubject})${sourceLabel ? ` dari ${sourceLabel}` : ''}.${skippedForbidden > 0 ? ` (${skippedForbidden} baris di luar wewenang dilewati.)` : ''} Simpan semua sekaligus?`,
      confirmLabel: 'Ya, Simpan Semua Kelas',
      onConfirm: () => {
        onUpsertGradesBatch(updates);
        setDailyDirty(false);
        setExamDirty(false);
        setMultiImportOpen(false);
        setMultiPasteText('');
        onToast(
          'success',
          `${updates.length} nilai pada ${countByClass.size} kelas (${modeLabel}) berhasil diimpor & disimpan.`
        );
      },
      onCancel: () => {
        onToast('info', 'Impor nilai banyak kelas dibatalkan.');
      },
    });
  };

  const handleImportMultiClassPaste = () => {
    const matrix = parsePasteTextToMatrix(multiPasteText);
    if (matrix.length === 0) {
      onToast('error', 'Tempelkan baris data nilai banyak kelas dari Excel/CSV terlebih dahulu.');
      return;
    }
    applyMultiClassImportSheets([{ sheetName: '', rows: matrix }]);
  };

  const handleImportMultiClassFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const dataSheetNames = wb.SheetNames.filter(
        (n) => !normalizeLookupText(n).includes('panduan')
      );
      const sheets = (dataSheetNames.length > 0 ? dataSheetNames : wb.SheetNames.slice(0, 1)).map(
        (name) => ({
          sheetName: name,
          rows: XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], {
            header: 1,
            defval: '',
          }),
        })
      );
      if (sheets.length === 0) return;
      applyMultiClassImportSheets(sheets, `file "${file.name}"`);
    } catch {
      onToast('error', 'Gagal membaca file Excel/CSV.');
    } finally {
      if (multiFileInputRef.current) multiFileInputRef.current.value = '';
    }
  };

  // =========================================================================
  // EDIT / PINDAH MATA PELAJARAN NILAI
  // =========================================================================
  const periodSavedGrades = useMemo(
    () =>
      grades.filter(
        (g) =>
          g.academicYear === session.academicYear &&
          g.semester === session.semester &&
          (g.score !== null || Boolean(g.note && g.note.trim()))
      ),
    [grades, session.academicYear, session.semester]
  );

  const moveSourceSubjectOptions = useMemo(() => {
    const countMap = new Map<string, { name: string; count: number }>();
    subjectOptions.forEach((s) => {
      countMap.set(s.toLowerCase(), { name: s, count: 0 });
    });
    periodSavedGrades.forEach((g) => {
      if (!caps.isAdmin && !roleScope.canWriteGradeFor(g.className, g.subject)) return;
      const key = g.subject.trim().toLowerCase();
      const existing = countMap.get(key);
      if (existing) {
        existing.count += 1;
      } else {
        countMap.set(key, { name: g.subject, count: 1 });
      }
    });
    return Array.from(countMap.values());
  }, [subjectOptions, periodSavedGrades, caps.isAdmin, roleScope]);

  const moveTargetSubjectOptions = useMemo(() => {
    const srcLower = moveSourceSubject.trim().toLowerCase();
    return subjectOptions.filter((s) => s.trim().toLowerCase() !== srcLower);
  }, [subjectOptions, moveSourceSubject]);

  const moveSourceGrades = useMemo(() => {
    const srcLower = moveSourceSubject.trim().toLowerCase();
    if (!srcLower) return [];
    return periodSavedGrades.filter(
      (g) =>
        g.subject.trim().toLowerCase() === srcLower &&
        (caps.isAdmin || roleScope.canWriteGradeFor(g.className, g.subject))
    );
  }, [periodSavedGrades, moveSourceSubject, caps.isAdmin, roleScope]);

  const moveAvailableExamTypes = useMemo(() => {
    const map = new Map<string, number>();
    moveSourceGrades.forEach((g) => {
      if (isDailyGradeExamType(g.examType)) return;
      map.set(g.examType, (map.get(g.examType) || 0) + 1);
    });
    return Array.from(map.entries()).map(([examType, count]) => ({ examType, count }));
  }, [moveSourceGrades]);

  const moveAvailableDailyKeys = useMemo(() => {
    const map = new Map<string, number>();
    moveSourceGrades.forEach((g) => {
      if (!isDailyGradeExamType(g.examType)) return;
      map.set(g.examType, (map.get(g.examType) || 0) + 1);
    });
    return Array.from(map.entries())
      .map(([examType, count]) => ({
        examType,
        label: formatDailyGradeLabel(examType),
        count,
      }))
      .sort((a, b) => b.examType.localeCompare(a.examType));
  }, [moveSourceGrades]);

  const moveScopedGrades = useMemo(() => {
    if (moveScopeMode === 'exam') {
      if (!moveSelectedExamType) return [];
      return moveSourceGrades.filter((g) => g.examType === moveSelectedExamType);
    }
    if (moveScopeMode === 'daily') {
      if (!moveSelectedDailyKey) return [];
      return moveSourceGrades.filter((g) => g.examType === moveSelectedDailyKey);
    }
    return moveSourceGrades;
  }, [moveSourceGrades, moveScopeMode, moveSelectedExamType, moveSelectedDailyKey]);

  const moveClassCandidates = useMemo(() => {
    const countByClass = new Map<string, number>();
    moveScopedGrades.forEach((g) => {
      countByClass.set(g.className, (countByClass.get(g.className) || 0) + 1);
    });
    return Array.from(countByClass.entries())
      .sort(([a], [b]) => compareClassNames(a, b))
      .map(([className, count]) => ({
        className,
        count,
        canMoveToTarget:
          !moveTargetSubject ||
          caps.isAdmin ||
          roleScope.canWriteGradeFor(className, moveTargetSubject),
      }));
  }, [moveScopedGrades, moveTargetSubject, caps.isAdmin, roleScope]);

  const moveCheckedStudentIds = useMemo(() => {
    const srcLower = moveSourceSubject.trim().toLowerCase();
    if (!srcLower) return [];
    if (
      activeSubMenu === 'daily' &&
      dailySubject.trim().toLowerCase() === srcLower &&
      selectedDailyStudentIds.size > 0
    ) {
      return Array.from(selectedDailyStudentIds);
    }
    if (
      activeSubMenu === 'exam' &&
      selectedSubject.trim().toLowerCase() === srcLower &&
      selectedExamStudentIds.size > 0
    ) {
      return Array.from(selectedExamStudentIds);
    }
    if (
      activeSubMenu === 'matrix' &&
      matrixSubject.trim().toLowerCase() === srcLower &&
      selectedMatrixIds.size > 0
    ) {
      return Array.from(selectedMatrixIds);
    }
    return [];
  }, [
    moveSourceSubject,
    activeSubMenu,
    dailySubject,
    selectedDailyStudentIds,
    selectedSubject,
    selectedExamStudentIds,
    matrixSubject,
    selectedMatrixIds,
  ]);

  const moveActiveClassSet = useMemo(
    () =>
      new Set(
        moveSelectedClasses.filter((cls) =>
          moveClassCandidates.some((c) => c.className === cls && c.canMoveToTarget)
        )
      ),
    [moveSelectedClasses, moveClassCandidates]
  );

  const movePreviewStats = useMemo(() => {
    const stSet =
      moveOnlyCheckedStudents && moveCheckedStudentIds.length > 0
        ? new Set(moveCheckedStudentIds)
        : null;
    const tgtLower = moveTargetSubject.trim().toLowerCase();
    const candidates = moveScopedGrades.filter(
      (g) =>
        moveActiveClassSet.has(g.className) &&
        (!stSet || stSet.has(g.studentId)) &&
        (!tgtLower || caps.isAdmin || roleScope.canWriteGradeFor(g.className, moveTargetSubject))
    );

    if (!tgtLower) {
      return {
        totalMatched: candidates.length,
        conflictCount: 0,
        processCount: candidates.length,
      };
    }

    const existingTargetSet = new Set(
      periodSavedGrades
        .filter((g) => g.subject.trim().toLowerCase() === tgtLower)
        .map((g) => `${g.className}__${g.examType}__${g.studentId}`)
    );

    let conflictCount = 0;
    candidates.forEach((g) => {
      if (existingTargetSet.has(`${g.className}__${g.examType}__${g.studentId}`)) {
        conflictCount += 1;
      }
    });

    const processCount = moveOverwriteExisting
      ? candidates.length
      : candidates.length - conflictCount;

    return {
      totalMatched: candidates.length,
      conflictCount,
      processCount,
    };
  }, [
    moveOnlyCheckedStudents,
    moveCheckedStudentIds,
    moveTargetSubject,
    moveScopedGrades,
    moveActiveClassSet,
    caps.isAdmin,
    roleScope,
    periodSavedGrades,
    moveOverwriteExisting,
  ]);

  const syncMoveScopeAndClassesForSource = (
    srcSubj: string,
    preferredScope?: 'exam' | 'daily' | 'all',
    preferredExam?: string,
    preferredDaily?: string,
    preferredClass?: string
  ) => {
    const srcLower = srcSubj.trim().toLowerCase();
    const matching = periodSavedGrades.filter(
      (g) =>
        g.subject.trim().toLowerCase() === srcLower &&
        (caps.isAdmin || roleScope.canWriteGradeFor(g.className, g.subject))
    );
    const examList = Array.from(
      new Set(matching.filter((g) => !isDailyGradeExamType(g.examType)).map((g) => g.examType))
    );
    const dailyList = Array.from(
      new Set(matching.filter((g) => isDailyGradeExamType(g.examType)).map((g) => g.examType))
    ).sort((a, b) => b.localeCompare(a));

    let nextScope: 'exam' | 'daily' | 'all' = preferredScope || 'all';
    if (nextScope === 'exam' && examList.length === 0) {
      nextScope = dailyList.length > 0 ? 'daily' : 'all';
    } else if (nextScope === 'daily' && dailyList.length === 0) {
      nextScope = examList.length > 0 ? 'exam' : 'all';
    }

    const nextExam =
      preferredExam && examList.includes(preferredExam) ? preferredExam : examList[0] || '';
    const nextDaily =
      preferredDaily && dailyList.includes(preferredDaily) ? preferredDaily : dailyList[0] || '';

    const scoped =
      nextScope === 'exam'
        ? matching.filter((g) => g.examType === nextExam)
        : nextScope === 'daily'
        ? matching.filter((g) => g.examType === nextDaily)
        : matching;
    const classesWithData = Array.from(new Set(scoped.map((g) => g.className))).sort(
      compareClassNames
    );

    setMoveScopeMode(nextScope);
    setMoveSelectedExamType(nextExam);
    setMoveSelectedDailyKey(nextDaily);
    setMoveSelectedClasses(
      preferredClass && classesWithData.includes(preferredClass)
        ? [preferredClass]
        : classesWithData
    );
  };

  const openMoveSubjectModal = () => {
    const firstWithGrades =
      moveSourceSubjectOptions.find((o) => o.count > 0)?.name ||
      moveSourceSubjectOptions[0]?.name ||
      '';
    const preferredSrc =
      (activeSubMenu === 'daily'
        ? dailySubject
        : activeSubMenu === 'matrix'
        ? matrixSubject
        : selectedSubject) || firstWithGrades;
    const preferredClass =
      activeSubMenu === 'daily'
        ? dailyClass
        : activeSubMenu === 'matrix'
        ? matrixClass
        : selectedClass;
    const preferredScope: 'exam' | 'daily' | 'all' =
      activeSubMenu === 'daily' && dailyExamType
        ? 'daily'
        : activeSubMenu === 'exam' && selectedExamType
        ? 'exam'
        : 'all';

    setMoveSourceSubject(preferredSrc);
    const nextTarget =
      subjectOptions.find((s) => s.trim().toLowerCase() !== preferredSrc.trim().toLowerCase()) ||
      '';
    setMoveTargetSubject(nextTarget);
    setMoveOnlyCheckedStudents(false);
    setMoveOverwriteExisting(false);
    setMoveDeleteSource(true);
    syncMoveScopeAndClassesForSource(
      preferredSrc,
      preferredScope,
      selectedExamType,
      dailyExamType,
      preferredClass
    );
    setMoveSubjectOpen(true);
  };

  const handleMoveSourceSubjectChange = (nextSrc: string) => {
    setMoveSourceSubject(nextSrc);
    if (nextSrc.trim().toLowerCase() === moveTargetSubject.trim().toLowerCase()) {
      const alt =
        subjectOptions.find((s) => s.trim().toLowerCase() !== nextSrc.trim().toLowerCase()) || '';
      setMoveTargetSubject(alt);
    }
    setMoveOnlyCheckedStudents(false);
    syncMoveScopeAndClassesForSource(nextSrc, 'all');
  };

  const handleMoveScopeModeChange = (nextMode: 'exam' | 'daily' | 'all') => {
    setMoveScopeMode(nextMode);
    const nextExam =
      nextMode === 'exam' && !moveSelectedExamType
        ? moveAvailableExamTypes[0]?.examType || ''
        : moveSelectedExamType;
    const nextDaily =
      nextMode === 'daily' && !moveSelectedDailyKey
        ? moveAvailableDailyKeys[0]?.examType || ''
        : moveSelectedDailyKey;
    if (nextMode === 'exam' && !moveSelectedExamType) setMoveSelectedExamType(nextExam);
    if (nextMode === 'daily' && !moveSelectedDailyKey) setMoveSelectedDailyKey(nextDaily);

    const scoped =
      nextMode === 'exam'
        ? moveSourceGrades.filter((g) => g.examType === nextExam)
        : nextMode === 'daily'
        ? moveSourceGrades.filter((g) => g.examType === nextDaily)
        : moveSourceGrades;
    const classesWithData = Array.from(new Set(scoped.map((g) => g.className))).sort(
      compareClassNames
    );
    setMoveSelectedClasses(classesWithData);
  };

  const toggleMoveClassItem = (cls: string) => {
    setMoveSelectedClasses((prev) =>
      prev.includes(cls) ? prev.filter((c) => c !== cls) : [...prev, cls]
    );
  };

  const handleExecuteMoveSubject = () => {
    if (!moveSourceSubject || !moveTargetSubject) {
      onToast('error', 'Pilih mata pelajaran asal dan mata pelajaran tujuan.');
      return;
    }
    if (moveSourceSubject.trim().toLowerCase() === moveTargetSubject.trim().toLowerCase()) {
      onToast('error', 'Mata pelajaran asal dan tujuan tidak boleh sama.');
      return;
    }
    if (moveActiveClassSet.size === 0) {
      onToast('error', 'Pilih minimal 1 kelas yang nilainya akan dipindahkan.');
      return;
    }
    if (movePreviewStats.totalMatched === 0) {
      onToast('error', 'Tidak ada nilai tersimpan yang cocok untuk dipindahkan.');
      return;
    }
    if (movePreviewStats.processCount === 0 && movePreviewStats.conflictCount > 0) {
      onToast(
        'info',
        `Semua ${movePreviewStats.conflictCount} nilai sudah terisi di "${moveTargetSubject}". Centang "Timpa nilai yang sudah ada" jika ingin menggantinya.`
      );
      return;
    }

    const examTypesFilter =
      moveScopeMode === 'exam' && moveSelectedExamType
        ? [moveSelectedExamType]
        : moveScopeMode === 'daily' && moveSelectedDailyKey
        ? [moveSelectedDailyKey]
        : undefined;
    const studentIdsFilter =
      moveOnlyCheckedStudents && moveCheckedStudentIds.length > 0
        ? moveCheckedStudentIds
        : undefined;
    const targetClasses = Array.from(moveActiveClassSet);
    const scopeText =
      moveScopeMode === 'exam'
        ? moveSelectedExamType
        : moveScopeMode === 'daily'
        ? formatDailyGradeLabel(moveSelectedDailyKey)
        : 'Semua Jenis Ujian & Harian';

    onConfirm({
      title: moveDeleteSource ? 'Pindahkan Mata Pelajaran Nilai?' : 'Salin Nilai ke Mata Pelajaran Lain?',
      description: `${moveDeleteSource ? 'Pindahkan' : 'Salin'} ${movePreviewStats.processCount} entri nilai (${scopeText}) pada kelas ${targetClasses.join(', ')} dari "${moveSourceSubject}" ke "${moveTargetSubject}"?${
        movePreviewStats.conflictCount > 0 && !moveOverwriteExisting
          ? ` (${movePreviewStats.conflictCount} nilai yang sudah ada di "${moveTargetSubject}" akan dipertahankan.)`
          : ''
      }`,
      confirmLabel: moveDeleteSource ? 'Ya, Pindahkan Nilai' : 'Ya, Salin Nilai',
      onConfirm: () => {
        const res = onMoveGradesSubject({
          sourceSubject: moveSourceSubject,
          targetSubject: moveTargetSubject,
          classNames: targetClasses,
          examTypes: examTypesFilter,
          studentIds: studentIdsFilter,
          overwriteExisting: moveOverwriteExisting,
          deleteSource: moveDeleteSource,
        });
        if (res.movedCount === 0) {
          onToast(
            'info',
            res.skippedConflict > 0
              ? `${res.skippedConflict} nilai dilewati karena sudah ada di "${moveTargetSubject}".`
              : 'Tidak ada nilai yang dipindahkan.'
          );
          return;
        }

        const srcLower = moveSourceSubject.trim().toLowerCase();
        if (activeSubMenu === 'daily' && dailySubject.trim().toLowerCase() === srcLower) {
          setDailySubject(moveTargetSubject);
          setDailyDirty(false);
        } else if (activeSubMenu === 'exam' && selectedSubject.trim().toLowerCase() === srcLower) {
          setSelectedSubject(moveTargetSubject);
          setExamDirty(false);
        } else if (activeSubMenu === 'matrix' && matrixSubject.trim().toLowerCase() === srcLower) {
          setMatrixSubject(moveTargetSubject);
          setMatrixDirty(false);
        }

        setMoveSubjectOpen(false);
        onToast(
          'success',
          `${res.movedCount} nilai berhasil ${
            moveDeleteSource ? 'dipindahkan' : 'disalin'
          } dari "${moveSourceSubject}" ke "${moveTargetSubject}"${
            res.skippedConflict > 0 ? ` (${res.skippedConflict} bentrok dilewati)` : ''
          }.`
        );
      },
    });
  };

  return (
    <div className="space-y-6">
      {(roleScope.emptyScopeNotice || caps.isPrincipal || caps.isWaliKelas) && (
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
              <strong>Mode Supervisi Kepala Sekolah (Baca-Saja):</strong> Anda dapat memantau seluruh daftar nilai harian, nilai ujian, dan matriks nilai siswa per kelas/mapel serta mencetaknya. Pengeditan nilai dibatasi hanya untuk Guru Pengampu &amp; Admin.
            </p>
          ) : (
            <p>
              <strong>Mode Wali Kelas:</strong> Anda dapat memantau semua mata pelajaran pada kelas perwalian (<strong>{roleScope.homeroomClasses.join(', ') || '-'}</strong>). Input/edit nilai hanya aktif untuk mata pelajaran yang Anda ampu.
            </p>
          )}
        </div>
      )}

      {/* SUB-MENU NAVIGASI NILAI & MATRIKS */}
      <nav
        aria-label="Sub-menu Nilai dan Matriks"
        className="bg-white border border-slate-200 rounded-xl p-1.5 flex items-center justify-between gap-1.5 overflow-x-auto no-scrollbar"
      >
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => handleSwitchSubMenu('daily')}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'daily'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <CalendarDays className="w-4 h-4 shrink-0" />
            <span>Input Nilai Harian</span>
            {totalDailySessionsInPeriod > 0 && (
              <span
                className={`px-1.5 py-0.5 rounded text-[11px] font-bold tabular-nums ${
                  activeSubMenu === 'daily'
                    ? 'bg-white/20 text-white'
                    : 'bg-indigo-50 text-indigo-700'
                }`}
              >
                {totalDailySessionsInPeriod}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => handleSwitchSubMenu('exam')}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'exam'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <ClipboardList className="w-4 h-4 shrink-0" />
            <span>Input Nilai per Jenis Ujian</span>
          </button>

          <button
            type="button"
            onClick={() => handleSwitchSubMenu('matrix')}
            className={`app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-2 whitespace-nowrap shrink-0 ${
              activeSubMenu === 'matrix'
                ? 'bg-indigo-600 text-white shadow-xs'
                : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <Grid3x3 className="w-4 h-4 shrink-0" />
            <span>Riwayat Matriks Nilai per Kelas</span>
          </button>
        </div>

        {caps.canWriteGrades && classOptions.length > 0 && (
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={openMoveSubjectModal}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg border border-amber-200 bg-amber-50 hover:bg-amber-100 text-amber-800 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
              title="Pindahkan nilai yang salah input ke mata pelajaran lain"
            >
              <ArrowRightLeft className="w-4 h-4 shrink-0" />
              <span>Edit Mapel</span>
            </button>
            <button
              type="button"
              onClick={() => openMultiClassImportModal()}
              className="app-pressable px-3.5 py-2 min-h-[44px] sm:min-h-0 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs sm:text-sm font-semibold transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Layers className="w-4 h-4 shrink-0" />
              <span>Impor Banyak Kelas</span>
            </button>
          </div>
        )}
      </nav>

      {/* BAGIAN 1: INPUT NILAI HARIAN */}
      {activeSubMenu === 'daily' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
            <div className="flex flex-col xl:flex-row xl:items-end xl:justify-between gap-3">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h2 className="text-base font-bold text-slate-900">
                    1. Input Nilai Harian
                  </h2>
                  <span className="text-xs text-slate-500">
                    · {dailyClass || '-'} · {dailySubject || '-'} · {dailyDate ? formatShortDateId(dailyDate) : '-'}
                  </span>
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  TA {session.academicYear} · Semester {session.semester} — Catat penilaian harian per tanggal &amp; kegiatan, pantau rata-rata harian siswa, atau salin ke Nilai Ujian
                </p>
              </div>

              <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full xl:w-auto">
                <div className="w-full sm:w-auto">
                  <label htmlFor="grd-daily-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kelas
                  </label>
                  <select
                    id="grd-daily-class"
                    value={dailyClass}
                    onChange={(e) => {
                      const nextCls = e.target.value;
                      confirmDiscardGradesIfDirty(
                        dailyDirty,
                        () => setDailyDirty(false),
                        'Nilai Harian',
                        () => {
                          setDailyClass(nextCls);
                          setDailySubject(resolveSubjectForClass(nextCls, dailySubject));
                        }
                      );
                    }}
                    aria-label="Pilih kelas nilai harian"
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
                  <label htmlFor="grd-daily-subject" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Mata Pelajaran
                  </label>
                  <select
                    id="grd-daily-subject"
                    value={dailySubject}
                    onChange={(e) => {
                      const nextSubject = e.target.value;
                      confirmDiscardGradesIfDirty(
                        dailyDirty,
                        () => setDailyDirty(false),
                        'Nilai Harian',
                        () => setDailySubject(nextSubject)
                      );
                    }}
                    aria-label="Pilih mata pelajaran nilai harian"
                    className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Mapel--</option>
                    {subjectOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="w-full sm:w-auto">
                  <label htmlFor="grd-daily-date" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Tanggal
                  </label>
                  <input
                    id="grd-daily-date"
                    type="date"
                    value={dailyDate}
                    onChange={(e) => {
                      const nextDate = e.target.value;
                      confirmDiscardGradesIfDirty(
                        dailyDirty,
                        () => setDailyDirty(false),
                        'Nilai Harian',
                        () => setDailyDate(nextDate)
                      );
                    }}
                    aria-label="Tanggal penilaian harian"
                    className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  />
                </div>

                <div className="w-full sm:w-auto sm:min-w-[210px]">
                  <label htmlFor="grd-daily-label" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kegiatan / Materi (Opsional)
                  </label>
                  <input
                    id="grd-daily-label"
                    type="text"
                    maxLength={40}
                    value={dailyLabel}
                    onChange={(e) => {
                      const nextLabel = e.target.value;
                      confirmDiscardGradesIfDirty(
                        dailyDirty,
                        () => setDailyDirty(false),
                        'Nilai Harian',
                        () => setDailyLabel(nextLabel)
                      );
                    }}
                    placeholder="Mis. Kuis 1 / Tugas / Praktik"
                    aria-label="Keterangan nilai harian"
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  />
                </div>
              </div>
            </div>

            {dailyClass && dailySubject && savedDailySessions.length > 0 && (
              <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center gap-2">
                <span className="text-[11px] font-semibold text-slate-500">
                  Sesi Tersimpan ({savedDailySessions.length}):
                </span>
                {savedDailySessions.map((sess) => {
                  const isActive = sess.examType === dailyExamType;
                  return (
                    <div
                      key={sess.examType}
                      className={`inline-flex items-center rounded-lg border text-xs transition-colors ${
                        isActive
                          ? 'bg-indigo-600 border-indigo-600 text-white'
                          : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          if (sess.examType === dailyExamType) return;
                          confirmDiscardGradesIfDirty(
                            dailyDirty,
                            () => setDailyDirty(false),
                            'Nilai Harian',
                            () => {
                              setDailyDate(sess.date);
                              setDailyLabel(sess.label);
                            }
                          );
                        }}
                        className="px-2.5 py-1 font-medium whitespace-nowrap inline-flex items-center gap-1.5"
                        title={`Muat sesi ${sess.displayLabel}`}
                      >
                        <span>{formatShortDateId(sess.date)}</span>
                        {sess.label && (
                          <span className="opacity-90">· {sess.label}</span>
                        )}
                        <span
                          className={`text-[10px] font-mono-tabular px-1 rounded ${
                            isActive
                              ? 'bg-white/20 text-white'
                              : 'bg-white text-slate-600 border border-slate-200'
                          }`}
                        >
                          {sess.filledCount}
                          {sess.avgScore !== null ? ` · Ø${sess.avgScore.toFixed(0)}` : ''}
                        </span>
                      </button>
                      {canEditDaily && (
                        <button
                          type="button"
                          onClick={() => handleDeleteDailySession(sess.examType, sess.displayLabel)}
                          title={`Hapus sesi ${sess.displayLabel}`}
                          aria-label={`Hapus sesi ${sess.displayLabel}`}
                          className={`pr-2 pl-0.5 py-1 transition-colors ${
                            isActive
                              ? 'text-white/80 hover:text-white'
                              : 'text-slate-400 hover:text-rose-600'
                          }`}
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  );
                })}
                {currentSavedDailySession && (
                  <button
                    type="button"
                    onClick={() => {
                      confirmDiscardGradesIfDirty(
                        dailyDirty,
                        () => setDailyDirty(false),
                        'Nilai Harian',
                        () => {
                          setDailyDate(getTodayISO());
                          setDailyLabel('');
                        }
                      );
                    }}
                    className="px-2.5 py-1 rounded-lg border border-dashed border-slate-300 text-xs font-semibold text-slate-600 hover:bg-slate-50 inline-flex items-center gap-1 whitespace-nowrap"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Sesi Baru
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Daily toolbar */}
          <div className="px-4 sm:px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs sm:text-sm">
                <span className="text-slate-600">
                  Rata-rata Sesi:{' '}
                  <strong className="text-indigo-700 font-mono-tabular text-base">
                    {dailyLiveStats.average !== null ? dailyLiveStats.average.toFixed(1) : '-'}
                  </strong>
                </span>
                <span className="text-slate-400 hidden sm:inline">·</span>
                <span className="text-xs text-slate-500">
                  Terisi: <strong>{dailyLiveStats.filledCount}</strong>/{dailyStudents.length} · KKM Sekolah: 75
                </span>
                {assignedDailyTeachers.length > 0 && (
                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium">
                    Guru Pengampu: {assignedDailyTeachers.map((t) => t.name).join(', ')}
                  </span>
                )}
              </div>

              {canEditDaily ? (
                <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
                  <button
                    type="button"
                    onClick={() => {
                      if (!hasDailySelection) {
                        onToast('error', 'Pilih Kelas, Mata Pelajaran, dan Tanggal terlebih dahulu.');
                        return;
                      }
                      setShowDailyImportBox((prev) => !prev);
                    }}
                    disabled={!hasDailySelection}
                    className="app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {showDailyImportBox ? 'Tutup Impor' : 'Impor Nilai'}
                  </button>
                  <button
                    type="button"
                    onClick={handleDailyAutoKkm75}
                    disabled={!hasDailySelection || dailyStudents.length === 0}
                    className="app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-3 py-2 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-800 text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Sparkles className="w-3.5 h-3.5" />
                    Auto KKM 75
                  </button>
                  <button
                    type="button"
                    onClick={handleSaveDailyGrades}
                    disabled={!hasDailySelection || dailyStudents.length === 0}
                    className="app-pressable min-h-[44px] sm:min-h-0 w-full sm:w-auto px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Save className="w-4 h-4" />
                    Simpan Nilai Harian
                  </button>
                </div>
              ) : (
                hasDailySelection && (
                  <span className="px-2.5 py-1 rounded-md bg-slate-200/80 text-slate-700 text-xs font-semibold">
                    Mode Baca-Saja
                  </span>
                )
              )}
            </div>

            {showDailyImportBox && (
              <div className="p-3.5 rounded-xl bg-white border border-slate-200 space-y-2.5">
                <p className="text-xs text-slate-600">
                  Unduh template Excel atau tempel data dengan format <strong>NIS, Nama Siswa (opsional), Nilai (0–100), Catatan</strong> lalu unggah file <strong>.xlsx / .xls / .csv</strong> untuk tanggal <strong>{formatShortDateId(dailyDate)}</strong>.
                </p>
                <textarea
                  rows={3}
                  value={dailyPasteText}
                  onChange={(e) => setDailyPasteText(e.target.value)}
                  placeholder="Contoh: 25001&#9;88&#9;Aktif berdiskusi"
                  className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleDownloadDailyTemplate}
                      className="px-3 py-1.5 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                      Unduh Template (.xlsx)
                    </button>
                    <input
                      ref={dailyFileInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleImportDailyFile}
                      className="hidden"
                      id="daily-grade-file-upload"
                    />
                    <label
                      htmlFor="daily-grade-file-upload"
                      className="cursor-pointer px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                    >
                      <Upload className="w-3.5 h-3.5 text-indigo-600" />
                      Unggah Excel / CSV
                    </label>
                    <button
                      type="button"
                      onClick={() => openMultiClassImportModal('daily')}
                      className="px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <Layers className="w-3.5 h-3.5" />
                      Banyak Kelas Sekaligus
                    </button>
                  </div>
                  <button
                    type="button"
                    onClick={handleImportDailyPaste}
                    className="px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Terapkan Impor Nilai
                  </button>
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200/80">
              <span className="text-xs text-slate-500">
                {selectedDailyStudentIds.size > 0
                  ? `${selectedDailyStudentIds.size} siswa dipilih`
                  : `${dailyStudents.length} siswa · ${dailyExamType ? formatDailyGradeLabel(dailyExamType) : 'Nilai Harian'}`}
              </span>
              <TableExportToolbar
                selectedCount={selectedDailyStudentIds.size}
                defaultOrientation="portrait"
                onDeleteSelected={
                  canEditDaily
                    ? () =>
                        handleClearDailyStudents(
                          Array.from(selectedDailyStudentIds),
                          `${selectedDailyStudentIds.size} siswa terpilih`
                        )
                    : undefined
                }
                onDownloadTemplate={canEditDaily ? handleDownloadDailyTemplate : undefined}
                onExportXlsx={() => {
                  const { headers, rows } = buildDailyDataset();
                  exportRowsToXlsx(
                    'Nilai Harian',
                    headers,
                    rows,
                    `Nilai_Harian_${dailyClass}_${dailySubject}_${dailyDate}.xlsx`
                  );
                  onToast('success', 'Nilai harian diekspor ke XLSX.');
                }}
                onExportXls={() => {
                  const { headers, rows } = buildDailyDataset();
                  exportRowsToXls(
                    'Nilai Harian',
                    headers,
                    rows,
                    `Nilai_Harian_${dailyClass}_${dailySubject}_${dailyDate}.xls`
                  );
                  onToast('success', 'Nilai harian diekspor ke XLS.');
                }}
                onExportWord={(cfg) => {
                  const { headers, rows } = buildDailyDataset();
                  exportDatasetToWordDoc({
                    db,
                    title: `DAFTAR NILAI HARIAN KELAS ${dailyClass}`,
                    subtitle: `${dailySubject} · ${dailyExamType ? formatDailyGradeLabel(dailyExamType) : ''} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Nilai_Harian_${dailyClass}_${dailyDate}.doc`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen Word (.doc) Nilai Harian diunduh.');
                }}
                onExportPdf={(cfg) => {
                  const { headers, rows } = buildDailyDataset();
                  exportDatasetToPdf({
                    db,
                    title: `DAFTAR NILAI HARIAN KELAS ${dailyClass}`,
                    subtitle: `${dailySubject} · ${dailyExamType ? formatDailyGradeLabel(dailyExamType) : ''} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Nilai_Harian_${dailyClass}_${dailyDate}.pdf`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen PDF Nilai Harian diunduh.');
                }}
                onPrint={(cfg) => {
                  const { headers, rows } = buildDailyDataset();
                  printDatasetExact({
                    db,
                    title: `DAFTAR NILAI HARIAN KELAS ${dailyClass}`,
                    subtitle: `${dailySubject} · ${dailyExamType ? formatDailyGradeLabel(dailyExamType) : ''} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('info', `Menyiapkan tampilan cetak nilai harian ${dailyClass}...`);
                }}
              />
            </div>
          </div>

          {dailyDirty && hasDailySelection && dailyStudents.length > 0 && (
            <div className="px-4 sm:px-5 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-amber-900">
              <span>
                <strong>Perubahan nilai harian belum disimpan.</strong> Klik <strong>Simpan Nilai Harian</strong> sebelum mengganti kelas, mapel, tanggal, atau menu.
              </span>
              {canEditDaily && (
                <button
                  type="button"
                  onClick={handleSaveDailyGrades}
                  className="app-pressable min-h-[36px] px-3 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 self-start sm:self-auto shrink-0"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Sekarang
                </button>
              )}
            </div>
          )}

          {/* Mobile Card View Nilai Harian (< 768px) */}
          <div className="md:hidden">
            {!hasDailySelection ? (
              <div className="px-4 py-10 text-center text-sm text-slate-500">
                Silakan pilih Kelas, Mata Pelajaran, dan Tanggal terlebih dahulu untuk mengisi nilai harian.
              </div>
            ) : dailyStudents.length === 0 ? (
              <div className="px-4 py-10 text-center text-sm text-slate-500">
                Belum ada siswa di kelas {dailyClass}.
              </div>
            ) : (
              <div className="divide-y divide-slate-100">
                <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                  <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                    <input
                      type="checkbox"
                      checked={
                        dailyStudents.length > 0 &&
                        dailyStudents.every((s) => selectedDailyStudentIds.has(s.id))
                      }
                      onChange={toggleSelectAllDailyStudents}
                      aria-label="Pilih semua siswa nilai harian"
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                    />
                    <span>Pilih semua ({dailyStudents.length} siswa)</span>
                  </label>
                </div>
                {dailyStudents.map((st, idx) => {
                  const row = dailyDraft[st.id] ?? { score: '', note: '', marker: 'neutral' };
                  const markerMeta =
                    MARKER_CONFIG.find((m) => m.id === row.marker) ?? MARKER_CONFIG[0];
                  const numScore = row.score.trim() === '' ? null : Number(row.score);
                  const avgStat = dailyStudentAverages.get(st.id);
                  const statusText =
                    numScore === null
                      ? 'Belum diisi'
                      : numScore >= 75
                      ? 'Tuntas'
                      : 'Remedial';
                  const statusBadge =
                    numScore === null
                      ? 'bg-slate-100 text-slate-500'
                      : numScore >= 75
                      ? 'bg-emerald-50 text-emerald-700'
                      : 'bg-rose-50 text-rose-700';
                  const checked = selectedDailyStudentIds.has(st.id);
                  return (
                    <div key={st.id} className={`p-4 space-y-3 ${markerMeta.rowBgClass}`}>
                      <div className="flex items-start justify-between gap-2">
                        <div className="flex items-start gap-2.5 min-w-0">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectDailyStudent(st.id)}
                            aria-label={`Pilih ${st.name}`}
                            className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                          />
                          <div className="min-w-0">
                            <button
                              type="button"
                              onClick={() => setDetailStudent(st)}
                              className="text-left text-sm font-bold text-slate-900 hover:text-indigo-600 hover:underline"
                            >
                              {idx + 1}. {st.name}
                            </button>
                            <p className="text-[11px] font-mono-tabular text-slate-500">
                              NIS: {st.nis}{st.className !== dailyClass ? ` · Asal: ${st.className}` : ''}
                            </p>
                          </div>
                        </div>
                        <span className={`px-2 py-0.5 rounded text-[11px] font-bold shrink-0 ${statusBadge}`}>
                          {statusText}
                        </span>
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <div className="flex items-center gap-2">
                          <input
                            type="number"
                            min={0}
                            max={100}
                            disabled={!canEditDaily}
                            value={row.score}
                            onChange={(e) => handleDailyScoreChange(st.id, e.target.value)}
                            placeholder="0-100"
                            aria-label={`Nilai harian ${st.name}`}
                            className="w-24 px-3 py-2 text-sm font-mono-tabular font-bold text-right border border-slate-200 bg-white rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600"
                          />
                          {avgStat && (
                            <span className="text-xs font-mono-tabular text-slate-600">
                              Rata:{' '}
                              <strong className={avgStat.avg >= 75 ? 'text-emerald-700' : 'text-rose-700'}>
                                {avgStat.avg.toFixed(1)}
                              </strong>{' '}
                              <span className="text-[10px] text-slate-400">({avgStat.count}x)</span>
                            </span>
                          )}
                        </div>

                        <div className="inline-flex items-center gap-2" role="radiogroup" aria-label={`Penanda baris ${st.name}`}>
                          {MARKER_CONFIG.map((m) => {
                            const active = row.marker === m.id;
                            return (
                              <button
                                key={m.id}
                                type="button"
                                disabled={!canEditDaily}
                                onClick={() => {
                                  setDailyDraft((prev) => ({
                                    ...prev,
                                    [st.id]: { ...row, marker: m.id },
                                  }));
                                  setDailyDirty(true);
                                }}
                                title={m.label}
                                aria-label={m.label}
                                className={`w-7 h-7 rounded-full ${m.dotClass} transition-transform ${
                                  active
                                    ? 'ring-2 ring-offset-2 ring-slate-900 scale-110'
                                    : 'opacity-50 hover:opacity-100'
                                } disabled:cursor-not-allowed`}
                              />
                            );
                          })}
                        </div>
                      </div>

                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          disabled={!canEditDaily}
                          value={row.note}
                          onChange={(e) => {
                            const nextNote = e.target.value;
                            setDailyDraft((prev) => ({
                              ...prev,
                              [st.id]: { ...row, note: nextNote },
                            }));
                            setDailyDirty(true);
                          }}
                          placeholder={canEditDaily ? 'Catatan opsional...' : '-'}
                          className="flex-1 min-w-0 px-3 py-2 text-xs border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100"
                        />
                        {canEditDaily && (
                          <button
                            type="button"
                            onClick={() => handleClearDailyStudents([st.id], st.name)}
                            className="app-pressable min-h-[44px] px-3 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1 shrink-0"
                            title="Kosongkan nilai harian siswa ini"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>Hapus</span>
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* Desktop & Tablet Table Nilai Harian (>= 768px) */}
          <div className="hidden md:block overflow-x-auto max-h-[420px] table-scroll">
            <table className="w-full text-left border-collapse text-sm">
              <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-3 py-3 w-10 text-center">
                    <input
                      type="checkbox"
                      checked={
                        dailyStudents.length > 0 &&
                        dailyStudents.every((s) => selectedDailyStudentIds.has(s.id))
                      }
                      onChange={toggleSelectAllDailyStudents}
                      aria-label="Pilih semua siswa nilai harian"
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                    />
                  </th>
                  <th className="px-3 py-3 w-10 text-center">No</th>
                  <th className="px-3 py-3 whitespace-nowrap">NIS</th>
                  <th className="px-3 py-3 whitespace-nowrap">NISN</th>
                  <th className="px-3 py-3 min-w-[180px]">Nama Siswa</th>
                  <th className="px-3 py-3 w-28 whitespace-nowrap">Nilai Harian</th>
                  <th className="px-3 py-3 whitespace-nowrap">Status KKM</th>
                  <th className="px-3 py-3 text-right whitespace-nowrap">Rata-rata Harian</th>
                  <th className="px-3 py-3 whitespace-nowrap">Penanda Baris</th>
                  <th className="px-3 py-3 min-w-[180px]">Catatan</th>
                  <th className="px-3 py-3 whitespace-nowrap text-right">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {!hasDailySelection ? (
                  <tr>
                    <td colSpan={11} className="px-4 py-10 text-center text-sm text-slate-500">
                      Silakan pilih Kelas, Mata Pelajaran, dan Tanggal terlebih dahulu untuk mengisi nilai harian.
                    </td>
                  </tr>
                ) : dailyStudents.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="px-4 py-10 text-center text-sm text-slate-500">
                      Belum ada siswa di kelas {dailyClass}.
                    </td>
                  </tr>
                ) : (
                  dailyStudents.map((st, idx) => {
                    const row = dailyDraft[st.id] ?? { score: '', note: '', marker: 'neutral' };
                    const markerMeta =
                      MARKER_CONFIG.find((m) => m.id === row.marker) ?? MARKER_CONFIG[0];
                    const numScore = row.score.trim() === '' ? null : Number(row.score);
                    const avgStat = dailyStudentAverages.get(st.id);
                    const statusText =
                      numScore === null
                        ? 'Belum diisi'
                        : numScore >= 75
                        ? 'Tuntas'
                        : 'Remedial';
                    const statusColor =
                      numScore === null
                        ? 'text-slate-400'
                        : numScore >= 75
                        ? 'text-emerald-700 font-semibold'
                        : 'text-rose-700 font-semibold';
                    const checked = selectedDailyStudentIds.has(st.id);

                    return (
                      <tr key={st.id} className={`${markerMeta.rowBgClass} transition-colors`}>
                        <td className="px-3 py-2.5 text-center">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectDailyStudent(st.id)}
                            aria-label={`Pilih ${st.name}`}
                            className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                          />
                        </td>
                        <td className="px-3 py-2.5 text-center text-xs text-slate-500 tabular-nums">
                          {idx + 1}
                        </td>
                        <td className="px-3 py-2.5 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nis}
                        </td>
                        <td className="px-3 py-2.5 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nisn || '-'}
                        </td>
                        <td className="px-3 py-2.5 font-medium text-slate-900 whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => setDetailStudent(st)}
                            title="Klik untuk melihat detail informasi siswa"
                            className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer"
                          >
                            {st.name}
                          </button>
                          {st.className !== dailyClass && (
                            <span className="ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                              Asal: {st.className}
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2.5">
                          <input
                            type="number"
                            min={0}
                            max={100}
                            disabled={!canEditDaily}
                            value={row.score}
                            onChange={(e) => handleDailyScoreChange(st.id, e.target.value)}
                            placeholder="-"
                            aria-label={`Nilai harian ${st.name}`}
                            className="w-24 px-2.5 py-1.5 text-sm font-mono-tabular text-right border border-slate-200 bg-white rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600 disabled:cursor-not-allowed"
                          />
                        </td>
                        <td className={`px-3 py-2.5 text-xs whitespace-nowrap ${statusColor}`}>
                          {statusText}
                        </td>
                        <td className="px-3 py-2.5 text-right text-xs font-mono-tabular whitespace-nowrap">
                          {avgStat ? (
                            <span
                              className={`font-semibold ${
                                avgStat.avg >= 75 ? 'text-emerald-700' : 'text-rose-700'
                              }`}
                              title={`Rata-rata dari ${avgStat.count} nilai harian`}
                            >
                              {avgStat.avg.toFixed(1)}{' '}
                              <span className="text-[10px] font-normal text-slate-400">
                                ({avgStat.count}x)
                              </span>
                            </span>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                        <td className="px-3 py-2.5 whitespace-nowrap">
                          <div className="inline-flex items-center gap-2" role="radiogroup" aria-label={`Penanda baris ${st.name}`}>
                            {MARKER_CONFIG.map((m) => {
                              const active = row.marker === m.id;
                              return (
                                <button
                                  key={m.id}
                                  type="button"
                                  disabled={!canEditDaily}
                                  onClick={() => {
                                    setDailyDraft((prev) => ({
                                      ...prev,
                                      [st.id]: { ...row, marker: m.id },
                                    }));
                                    setDailyDirty(true);
                                  }}
                                  title={m.label}
                                  aria-label={m.label}
                                  className={`w-5 h-5 rounded-full ${m.dotClass} transition-transform ${
                                    active
                                      ? 'ring-2 ring-offset-2 ring-slate-900 scale-110'
                                      : 'opacity-50 hover:opacity-100'
                                  } disabled:cursor-not-allowed disabled:hover:opacity-50`}
                                />
                              );
                            })}
                          </div>
                        </td>
                        <td className="px-3 py-2.5">
                          <input
                            type="text"
                            disabled={!canEditDaily}
                            value={row.note}
                            onChange={(e) => {
                              const nextNote = e.target.value;
                              setDailyDraft((prev) => ({
                                ...prev,
                                [st.id]: { ...row, note: nextNote },
                              }));
                              setDailyDirty(true);
                            }}
                            placeholder={canEditDaily ? 'Catatan opsional...' : '-'}
                            className="w-full px-2.5 py-1.5 text-xs border border-slate-200 bg-white rounded-md focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600 disabled:cursor-not-allowed"
                          />
                        </td>
                        <td className="px-3 py-2.5 text-right whitespace-nowrap">
                          {canEditDaily ? (
                            <button
                              type="button"
                              onClick={() => handleClearDailyStudents([st.id], st.name)}
                              className="px-2 py-1 rounded border border-rose-200 text-xs text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1 whitespace-nowrap"
                              title="Kosongkan nilai harian siswa ini"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              Hapus
                            </button>
                          ) : (
                            <span className="text-[11px] text-slate-400">Baca-saja</span>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {dailyClass && dailySubject && savedDailySessions.length > 0 && canEditDaily && dailyTargetExamTypes.length > 0 && (
            <div className="px-4 sm:px-5 py-3 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row sm:flex-wrap sm:items-center sm:justify-between gap-3">
              <div className="text-xs text-slate-600">
                Rekap <strong>{savedDailySessions.length} sesi harian</strong> ({dailyStudentAverages.size} siswa ternilai). Anda dapat menyalin rata-rata nilai harian ke kolom Nilai Ujian / Rapor:
              </div>
              <div className="flex flex-col sm:flex-row sm:items-center gap-2 w-full sm:w-auto">
                <select
                  value={copyTargetExamType}
                  onChange={(e) => setCopyTargetExamType(e.target.value)}
                  aria-label="Pilih jenis ujian tujuan"
                  className="w-full sm:w-auto px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                >
                  {dailyTargetExamTypes.map((ex) => (
                    <option key={ex} value={ex}>
                      {ex}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={handleCopyDailyAverageToExam}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                >
                  <ArrowRight className="w-3.5 h-3.5" />
                  Salin Rata-rata ke Nilai Ujian
                </button>
              </div>
            </div>
          )}
        </section>
      )}

      {/* BAGIAN 2: INPUT NILAI PER JENIS UJIAN */}
      {activeSubMenu === 'exam' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
            <div className="flex flex-col xl:flex-row xl:items-end xl:justify-between gap-3">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h2 className="text-base font-bold text-slate-900">
                    2. Input Nilai per Jenis Ujian
                  </h2>
                  <span className="text-xs text-slate-500">
                    · {selectedClass || '-'} · {selectedSubject || '-'} · {selectedExamType || '-'}
                  </span>
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  TA {session.academicYear} · Semester {session.semester} — Masukkan nilai 0–100, catatan siswa, serta penanda warna status belajar
                </p>
              </div>

              <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full xl:w-auto">
                <div className="w-full sm:w-auto">
                  <label htmlFor="grd-exam-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kelas
                  </label>
                  <select
                    id="grd-exam-class"
                    value={selectedClass}
                    onChange={(e) => {
                      const nextCls = e.target.value;
                      confirmDiscardGradesIfDirty(
                        examDirty,
                        () => setExamDirty(false),
                        'Nilai Ujian',
                        () => {
                          setSelectedClass(nextCls);
                          setSelectedSubject(resolveSubjectForClass(nextCls, selectedSubject));
                        }
                      );
                    }}
                    aria-label="Pilih kelas"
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
                  <label htmlFor="grd-exam-subject" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Mata Pelajaran
                  </label>
                  <select
                    id="grd-exam-subject"
                    value={selectedSubject}
                    onChange={(e) => {
                      const nextSubject = e.target.value;
                      confirmDiscardGradesIfDirty(
                        examDirty,
                        () => setExamDirty(false),
                        'Nilai Ujian',
                        () => setSelectedSubject(nextSubject)
                      );
                    }}
                    aria-label="Pilih mata pelajaran"
                    className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Mapel--</option>
                    {subjectOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="min-[430px]:col-span-2 sm:col-span-1 w-full sm:w-auto">
                  <div className="flex items-center justify-between gap-2 mb-1">
                    <label htmlFor="grd-exam-type" className="block text-[11px] font-semibold text-slate-600">
                      Jenis Ujian {examColumnInfo.isCustom ? '(Khusus Kelas)' : ''}
                    </label>
                    {selectedClass && selectedSubject && roleScope.canWriteGradeFor(selectedClass, selectedSubject) && (
                      <button
                        type="button"
                        onClick={() => {
                          confirmDiscardGradesIfDirty(
                            examDirty,
                            () => setExamDirty(false),
                            'Nilai Ujian',
                            () => {
                              setMatrixClass(selectedClass);
                              setMatrixSubject(selectedSubject);
                              setShowColumnManager(true);
                              setActiveSubMenu('matrix');
                            }
                          );
                        }}
                        className="text-[11px] font-semibold text-indigo-600 hover:text-indigo-700 whitespace-nowrap"
                      >
                        Atur Kolom
                      </button>
                    )}
                  </div>
                  <select
                    id="grd-exam-type"
                    value={selectedExamType}
                    onChange={(e) => {
                      const nextExam = e.target.value;
                      confirmDiscardGradesIfDirty(
                        examDirty,
                        () => setExamDirty(false),
                        'Nilai Ujian',
                        () => setSelectedExamType(nextExam)
                      );
                    }}
                    aria-label="Pilih jenis ujian"
                    className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Ujian--</option>
                    {examTypeOptions.map((ex) => (
                      <option key={ex} value={ex}>
                        {ex}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            </div>
          </div>

          {/* Live toolbar */}
          <div className="px-4 sm:px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs sm:text-sm">
                <span className="text-slate-600">
                  Rata-rata Live:{' '}
                  <strong className="text-indigo-700 font-mono-tabular text-base">
                    {liveAverage !== null ? liveAverage.toFixed(1) : '-'}
                  </strong>
                </span>
                <span className="text-slate-400 hidden sm:inline">·</span>
                <span className="text-xs text-slate-500">KKM Sekolah: 75</span>
                {assignedExamTeachers.length > 0 && (
                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 border border-indigo-200 text-indigo-800 text-[11px] font-medium">
                    Guru Pengampu: {assignedExamTeachers.map((t) => t.name).join(', ')}
                  </span>
                )}
              </div>

              {canEditExam ? (
                <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
                  <button
                    type="button"
                    onClick={() => {
                      if (!hasExamSelection) {
                        onToast('error', 'Pilih Kelas, Mata Pelajaran, dan Jenis Ujian terlebih dahulu.');
                        return;
                      }
                      setShowImportBox((prev) => !prev);
                    }}
                    disabled={!hasExamSelection}
                    className="app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {showImportBox ? 'Tutup Impor' : 'Impor Nilai'}
                  </button>
                  <button
                    type="button"
                    onClick={handleAutoKkm75}
                    disabled={!hasExamSelection || studentsInClass.length === 0}
                    className="app-pressable min-h-[44px] sm:min-h-0 flex-1 sm:flex-initial px-3 py-2 rounded-lg border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-800 text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Sparkles className="w-3.5 h-3.5" />
                    Auto KKM 75
                  </button>
                  <button
                    type="button"
                    onClick={handleSaveExamGrades}
                    disabled={!hasExamSelection || studentsInClass.length === 0}
                    className="app-pressable min-h-[44px] sm:min-h-0 w-full sm:w-auto px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Save className="w-4 h-4" />
                    Simpan Nilai
                  </button>
                </div>
              ) : (
                hasExamSelection && (
                  <span className="px-2.5 py-1 rounded-md bg-slate-200/80 text-slate-700 text-xs font-semibold">
                    Mode Baca-Saja
                  </span>
                )
              )}
            </div>

            {showImportBox && (
              <div className="p-3.5 rounded-xl bg-white border border-slate-200 space-y-2.5">
                <p className="text-xs text-slate-600">
                  Unduh template Excel atau tempel data dengan format <strong>NIS, Nama Siswa (opsional), Nilai (0–100), Catatan</strong> lalu unggah file <strong>.xlsx / .xls / .csv</strong> untuk <strong>{selectedExamType}</strong>.
                </p>
                <textarea
                  rows={3}
                  value={pasteText}
                  onChange={(e) => setPasteText(e.target.value)}
                  placeholder="Contoh: 25001&#9;88&#9;Sangat baik"
                  className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleDownloadGradeTemplate}
                      className="px-3 py-1.5 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                      Unduh Template (.xlsx)
                    </button>
                    <input
                      ref={fileInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleImportGradeFile}
                      className="hidden"
                      id="grade-file-upload"
                    />
                    <label
                      htmlFor="grade-file-upload"
                      className="cursor-pointer px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                    >
                      <Upload className="w-3.5 h-3.5 text-indigo-600" />
                      Unggah Excel / CSV
                    </label>
                    <button
                      type="button"
                      onClick={() => openMultiClassImportModal('exam')}
                      className="px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <Layers className="w-3.5 h-3.5" />
                      Banyak Kelas Sekaligus
                    </button>
                  </div>
                  <button
                    type="button"
                    onClick={handleImportPasteGrades}
                    className="px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Terapkan Impor Nilai
                  </button>
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200/80">
              <span className="text-xs text-slate-500">
                {selectedExamStudentIds.size > 0
                  ? `${selectedExamStudentIds.size} siswa dipilih`
                  : `${studentsInClass.length} siswa · ${selectedExamType || 'Jenis Ujian'}`}
              </span>
              <TableExportToolbar
                selectedCount={selectedExamStudentIds.size}
                defaultOrientation="portrait"
                onDeleteSelected={
                  canEditExam
                    ? () =>
                        handleClearExamGrades(
                          Array.from(selectedExamStudentIds),
                          `${selectedExamStudentIds.size} siswa terpilih`
                        )
                    : undefined
                }
                onDownloadTemplate={canEditExam ? handleDownloadGradeTemplate : undefined}
                onExportXlsx={() => {
                  const { headers, rows } = buildExamDataset();
                  exportRowsToXlsx(`Nilai ${selectedExamType}`, headers, rows, `Nilai_${selectedClass}_${selectedSubject}_${selectedExamType}.xlsx`);
                  onToast('success', 'Nilai ujian diekspor ke XLSX.');
                }}
                onExportXls={() => {
                  const { headers, rows } = buildExamDataset();
                  exportRowsToXls(`Nilai ${selectedExamType}`, headers, rows, `Nilai_${selectedClass}_${selectedSubject}_${selectedExamType}.xls`);
                  onToast('success', 'Nilai ujian diekspor ke XLS.');
                }}
                onExportWord={(cfg) => {
                  const { headers, rows } = buildExamDataset();
                  exportDatasetToWordDoc({
                    db,
                    title: `DAFTAR NILAI ${selectedExamType.toUpperCase()} KELAS ${selectedClass}`,
                    subtitle: `${selectedSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Nilai_${selectedClass}_${selectedExamType}.doc`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen Word (.doc) Nilai diunduh.');
                }}
                onExportPdf={(cfg) => {
                  const { headers, rows } = buildExamDataset();
                  exportDatasetToPdf({
                    db,
                    title: `DAFTAR NILAI ${selectedExamType.toUpperCase()} KELAS ${selectedClass}`,
                    subtitle: `${selectedSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Nilai_${selectedClass}_${selectedExamType}.pdf`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen PDF Nilai diunduh.');
                }}
                onPrint={(cfg) => {
                  const { headers, rows } = buildExamDataset();
                  printDatasetExact({
                    db,
                    title: `DAFTAR NILAI ${selectedExamType.toUpperCase()} KELAS ${selectedClass}`,
                    subtitle: `${selectedSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('info', `Menyiapkan tampilan cetak daftar nilai ${selectedClass}...`);
                }}
              />
            </div>
          </div>

          {examDirty && hasExamSelection && studentsInClass.length > 0 && (
            <div className="px-4 sm:px-5 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-amber-900">
              <span>
                <strong>Perubahan nilai ujian belum disimpan.</strong> Klik <strong>Simpan Nilai</strong> sebelum mengganti kelas, mapel, jenis ujian, atau menu.
              </span>
              {canEditExam && (
                <button
                  type="button"
                  onClick={handleSaveExamGrades}
                  className="app-pressable min-h-[36px] px-3 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 self-start sm:self-auto shrink-0"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Sekarang
                </button>
              )}
            </div>
          )}

          {/* Mobile Card View Input Nilai per Jenis Ujian (< 768px) */}
          <div className="md:hidden">
            {!hasExamSelection ? (
              <div className="px-4 py-10 text-center text-sm text-slate-500">
                Silakan pilih Kelas, Mata Pelajaran, dan Jenis Ujian terlebih dahulu.
              </div>
            ) : studentsInClass.length === 0 ? (
              <div className="px-4 py-10 text-center text-sm text-slate-500">
                Belum ada siswa di kelas {selectedClass}.
              </div>
            ) : (
              <div className="divide-y divide-slate-100">
                <div className="px-4 py-2.5 bg-slate-50 flex items-center justify-between gap-2">
                  <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer min-h-[36px]">
                    <input
                      type="checkbox"
                      checked={
                        studentsInClass.length > 0 &&
                        studentsInClass.every((s) => selectedExamStudentIds.has(s.id))
                      }
                      onChange={toggleSelectAllExamStudents}
                      aria-label="Pilih semua siswa"
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4"
                    />
                    <span>Pilih semua ({studentsInClass.length} siswa)</span>
                  </label>
                </div>
                {studentsInClass.map((st, idx) => {
                  const row = draftScores[st.id] ?? { score: '', note: '', marker: 'neutral' };
                  const markerMeta =
                    MARKER_CONFIG.find((m) => m.id === row.marker) ?? MARKER_CONFIG[0];
                  const numScore = row.score.trim() === '' ? null : Number(row.score);
                  const statusText =
                    numScore === null
                      ? 'Belum diisi'
                      : numScore >= 75
                      ? 'Tuntas'
                      : 'Remedial';
                  const statusBadge =
                    numScore === null
                      ? 'bg-slate-100 text-slate-500'
                      : numScore >= 75
                      ? 'bg-emerald-50 text-emerald-700'
                      : 'bg-rose-50 text-rose-700';
                  const checked = selectedExamStudentIds.has(st.id);
                  return (
                    <div key={st.id} className={`p-4 space-y-3 ${markerMeta.rowBgClass}`}>
                      <div className="flex items-start justify-between gap-2">
                        <div className="flex items-start gap-2.5 min-w-0">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectExamStudent(st.id)}
                            aria-label={`Pilih ${st.name}`}
                            className="mt-1 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600 w-4 h-4 shrink-0"
                          />
                          <div className="min-w-0">
                            <button
                              type="button"
                              onClick={() => setDetailStudent(st)}
                              className="text-left text-sm font-bold text-slate-900 hover:text-indigo-600 hover:underline"
                            >
                              {idx + 1}. {st.name}
                            </button>
                            <p className="text-[11px] font-mono-tabular text-slate-500">
                              NIS: {st.nis}{st.className !== selectedClass ? ` · Asal: ${st.className}` : ''}
                            </p>
                          </div>
                        </div>
                        <span className={`px-2 py-0.5 rounded text-[11px] font-bold shrink-0 ${statusBadge}`}>
                          {statusText}
                        </span>
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <input
                          type="number"
                          min={0}
                          max={100}
                          disabled={!canEditExam}
                          value={row.score}
                          onChange={(e) => handleScoreChange(st.id, e.target.value)}
                          placeholder="0-100"
                          aria-label={`Nilai ${st.name}`}
                          className="w-28 px-3 py-2 text-sm font-mono-tabular font-bold text-right border border-slate-200 bg-white rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600"
                        />

                        <div className="inline-flex items-center gap-2" role="radiogroup" aria-label={`Penanda baris ${st.name}`}>
                          {MARKER_CONFIG.map((m) => {
                            const active = row.marker === m.id;
                            return (
                              <button
                                key={m.id}
                                type="button"
                                disabled={!canEditExam}
                                onClick={() => {
                                  setDraftScores((prev) => ({
                                    ...prev,
                                    [st.id]: { ...row, marker: m.id },
                                  }));
                                  setExamDirty(true);
                                }}
                                title={m.label}
                                aria-label={m.label}
                                className={`w-7 h-7 rounded-full ${m.dotClass} transition-transform ${
                                  active
                                    ? 'ring-2 ring-offset-2 ring-slate-900 scale-110'
                                    : 'opacity-50 hover:opacity-100'
                                } disabled:cursor-not-allowed`}
                              />
                            );
                          })}
                        </div>
                      </div>

                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          disabled={!canEditExam}
                          value={row.note}
                          onChange={(e) => {
                            const nextNote = e.target.value;
                            setDraftScores((prev) => ({
                              ...prev,
                              [st.id]: { ...row, note: nextNote },
                            }));
                            setExamDirty(true);
                          }}
                          placeholder={canEditExam ? 'Catatan opsional...' : '-'}
                          className="flex-1 min-w-0 px-3 py-2 text-xs border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600 disabled:bg-slate-100"
                        />
                        {canEditExam && (
                          <button
                            type="button"
                            onClick={() => handleClearExamGrades([st.id], st.name)}
                            className="app-pressable min-h-[44px] px-3 py-2 rounded-lg border border-rose-200 text-xs font-semibold text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1 shrink-0"
                            title="Kosongkan nilai siswa ini"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>Hapus</span>
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* Desktop & Tablet Table Input Nilai per Jenis Ujian (>= 768px) */}
          <div className="hidden md:block overflow-x-auto max-h-[420px] table-scroll">
            <table className="w-full text-left border-collapse text-sm">
              <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                <tr>
                  <th className="px-3 py-3 w-10 text-center">
                    <input
                      type="checkbox"
                      checked={
                        studentsInClass.length > 0 &&
                        studentsInClass.every((s) => selectedExamStudentIds.has(s.id))
                      }
                      onChange={toggleSelectAllExamStudents}
                      aria-label="Pilih semua siswa"
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                    />
                  </th>
                  <th className="px-3 py-3 w-10 text-center">No</th>
                  <th className="px-3 py-3 whitespace-nowrap">NIS</th>
                  <th className="px-3 py-3 whitespace-nowrap">NISN</th>
                  <th className="px-3 py-3 min-w-[180px]">Nama Siswa</th>
                  <th className="px-3 py-3 w-28 whitespace-nowrap">Nilai (0–100)</th>
                  <th className="px-3 py-3 whitespace-nowrap">Status KKM</th>
                  <th className="px-3 py-3 whitespace-nowrap">Penanda Baris</th>
                  <th className="px-3 py-3 min-w-[180px]">Catatan</th>
                  <th className="px-3 py-3 whitespace-nowrap text-right">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {!hasExamSelection ? (
                  <tr>
                    <td colSpan={10} className="px-4 py-10 text-center text-sm text-slate-500">
                      Silakan pilih Kelas, Mata Pelajaran, dan Jenis Ujian terlebih dahulu.
                    </td>
                  </tr>
                ) : studentsInClass.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="px-4 py-10 text-center text-sm text-slate-500">
                      Belum ada siswa di kelas {selectedClass}.
                    </td>
                  </tr>
                ) : (
                  studentsInClass.map((st, idx) => {
                    const row = draftScores[st.id] ?? { score: '', note: '', marker: 'neutral' };
                    const markerMeta =
                      MARKER_CONFIG.find((m) => m.id === row.marker) ?? MARKER_CONFIG[0];
                    const numScore = row.score.trim() === '' ? null : Number(row.score);
                    const statusText =
                      numScore === null
                        ? 'Belum diisi'
                        : numScore >= 75
                        ? 'Tuntas'
                        : 'Remedial';
                    const statusColor =
                      numScore === null
                        ? 'text-slate-400'
                        : numScore >= 75
                        ? 'text-emerald-700 font-semibold'
                        : 'text-rose-700 font-semibold';
                    const checked = selectedExamStudentIds.has(st.id);

                    return (
                      <tr key={st.id} className={`${markerMeta.rowBgClass} transition-colors`}>
                        <td className="px-3 py-2.5 text-center">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectExamStudent(st.id)}
                            aria-label={`Pilih ${st.name}`}
                            className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                          />
                        </td>
                        <td className="px-3 py-2.5 text-center text-xs text-slate-500 tabular-nums">
                          {idx + 1}
                        </td>
                        <td className="px-3 py-2.5 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nis}
                        </td>
                        <td className="px-3 py-2.5 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nisn || '-'}
                        </td>
                        <td className="px-3 py-2.5 font-medium text-slate-900 whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => setDetailStudent(st)}
                            title="Klik untuk melihat detail informasi siswa"
                            className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer"
                          >
                            {st.name}
                          </button>
                          {st.className !== selectedClass && (
                            <span className="ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                              Asal: {st.className}
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2.5">
                          <input
                            type="number"
                            min={0}
                            max={100}
                            disabled={!canEditExam}
                            value={row.score}
                            onChange={(e) => handleScoreChange(st.id, e.target.value)}
                            placeholder="-"
                            aria-label={`Nilai ${st.name}`}
                            className="w-24 px-2.5 py-1.5 text-sm font-mono-tabular text-right border border-slate-200 bg-white rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600 disabled:cursor-not-allowed"
                          />
                        </td>
                        <td className={`px-3 py-2.5 text-xs whitespace-nowrap ${statusColor}`}>
                          {statusText}
                        </td>
                        <td className="px-3 py-2.5 whitespace-nowrap">
                          <div className="inline-flex items-center gap-2" role="radiogroup" aria-label={`Penanda baris ${st.name}`}>
                            {MARKER_CONFIG.map((m) => {
                              const active = row.marker === m.id;
                              return (
                                <button
                                  key={m.id}
                                  type="button"
                                  disabled={!canEditExam}
                                  onClick={() => {
                                    setDraftScores((prev) => ({
                                      ...prev,
                                      [st.id]: { ...row, marker: m.id },
                                    }));
                                    setExamDirty(true);
                                  }}
                                  title={m.label}
                                  aria-label={m.label}
                                  className={`w-5 h-5 rounded-full ${m.dotClass} transition-transform ${
                                    active
                                      ? 'ring-2 ring-offset-2 ring-slate-900 scale-110'
                                      : 'opacity-50 hover:opacity-100'
                                  } disabled:cursor-not-allowed disabled:hover:opacity-50`}
                                />
                              );
                            })}
                          </div>
                        </td>
                        <td className="px-3 py-2.5">
                          <input
                            type="text"
                            disabled={!canEditExam}
                            value={row.note}
                            onChange={(e) => {
                              const nextNote = e.target.value;
                              setDraftScores((prev) => ({
                                ...prev,
                                [st.id]: { ...row, note: nextNote },
                              }));
                              setExamDirty(true);
                            }}
                            placeholder={canEditExam ? 'Catatan opsional...' : '-'}
                            className="w-full px-2.5 py-1.5 text-xs border border-slate-200 bg-white rounded-md focus:outline-none focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600 disabled:cursor-not-allowed"
                          />
                        </td>
                        <td className="px-3 py-2.5 text-right whitespace-nowrap">
                          {canEditExam ? (
                            <button
                              type="button"
                              onClick={() => handleClearExamGrades([st.id], st.name)}
                              className="px-2 py-1 rounded border border-rose-200 text-xs text-rose-700 hover:bg-rose-50 inline-flex items-center gap-1 whitespace-nowrap"
                              title="Kosongkan nilai siswa ini"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              Hapus
                            </button>
                          ) : (
                            <span className="text-[11px] text-slate-400">Baca-saja</span>
                          )}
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

      {/* BAGIAN 3: RIWAYAT MATRIKS NILAI PER KELAS */}
      {activeSubMenu === 'matrix' && (
        <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3">
            <div className="flex flex-col lg:flex-row lg:items-end lg:justify-between gap-3">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h2 className="text-base font-bold text-slate-900">
                    3. Riwayat Matriks Nilai per Kelas
                  </h2>
                  <span className="text-xs text-slate-500">
                    · {matrixClass || '-'} · {matrixSubject || '-'}
                  </span>
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  TA {session.academicYear} · Semester {session.semester} — Leger nilai mendatar seluruh jenis ujian, edit langsung dan simpan
                </p>
              </div>

              <div className="grid grid-cols-1 min-[430px]:grid-cols-2 sm:flex sm:flex-wrap items-end gap-2.5 w-full lg:w-auto">
                <div className="w-full sm:w-auto">
                  <label htmlFor="grd-mat-class" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Kelas
                  </label>
                  <select
                    id="grd-mat-class"
                    value={matrixClass}
                    onChange={(e) => {
                      const nextCls = e.target.value;
                      confirmDiscardGradesIfDirty(
                        matrixDirty,
                        () => setMatrixDirty(false),
                        'Matriks Nilai',
                        () => {
                          setMatrixClass(nextCls);
                          setMatrixSubject(resolveSubjectForClass(nextCls, matrixSubject));
                        }
                      );
                    }}
                    aria-label="Pilih kelas matriks nilai"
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
                  <label htmlFor="grd-mat-subject" className="block text-[11px] font-semibold text-slate-600 mb-1">
                    Mata Pelajaran
                  </label>
                  <select
                    id="grd-mat-subject"
                    value={matrixSubject}
                    onChange={(e) => {
                      const nextSubject = e.target.value;
                      confirmDiscardGradesIfDirty(
                        matrixDirty,
                        () => setMatrixDirty(false),
                        'Matriks Nilai',
                        () => setMatrixSubject(nextSubject)
                      );
                    }}
                    aria-label="Pilih mata pelajaran matriks nilai"
                    className="w-full sm:w-auto px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Mapel--</option>
                    {subjectOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>

                {canEditMatrix && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        if (!hasMatrixSelection) {
                          onToast('error', 'Pilih Kelas dan Mata Pelajaran terlebih dahulu.');
                          return;
                        }
                        setShowMatrixImportBox((prev) => !prev);
                      }}
                      disabled={!hasMatrixSelection || matrixStudents.length === 0}
                      className="app-pressable min-[430px]:col-span-1 sm:col-span-1 w-full sm:w-auto min-h-[44px] sm:min-h-0 px-3 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      {showMatrixImportBox ? 'Tutup Impor' : 'Impor Matriks'}
                    </button>
                    <button
                      type="button"
                      onClick={handleSaveMatrix}
                      disabled={!matrixDirty || !hasMatrixSelection || matrixStudents.length === 0}
                      className={`app-pressable min-[430px]:col-span-1 sm:col-span-1 w-full sm:w-auto min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg text-xs sm:text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 ${
                        matrixDirty && hasMatrixSelection && matrixStudents.length > 0
                          ? 'bg-indigo-600 hover:bg-indigo-700 text-white'
                          : 'bg-slate-100 text-slate-400 cursor-not-allowed'
                      }`}
                    >
                      <Save className="w-4 h-4" />
                      Simpan Matriks
                    </button>
                  </>
                )}
              </div>
            </div>

            {showMatrixImportBox && canEditMatrix && hasMatrixSelection && (
              <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200 space-y-2.5">
                <p className="text-xs text-slate-600">
                  Unduh template matriks sesuai kolom aktif kelas <strong>{matrixClass}</strong> (<strong>{activeMatrixExamTypes.join(', ')}</strong>), lalu unggah file <strong>.xlsx / .xls / .csv</strong> atau tempel tabel nilai dari Excel.
                </p>
                <textarea
                  rows={3}
                  value={matrixPasteText}
                  onChange={(e) => setMatrixPasteText(e.target.value)}
                  placeholder={`Contoh: 25001\t85\t88\t90 (urutan kolom: ${activeMatrixExamTypes.join(', ')})`}
                  className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600"
                />
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={handleDownloadMatrixTemplate}
                      className="px-3 py-1.5 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                      Unduh Template Matriks (.xlsx)
                    </button>
                    <input
                      ref={matrixFileInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleImportMatrixFile}
                      className="hidden"
                      id="matrix-grade-file-upload"
                    />
                    <label
                      htmlFor="matrix-grade-file-upload"
                      className="cursor-pointer px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                    >
                      <Upload className="w-3.5 h-3.5 text-indigo-600" />
                      Unggah Excel / CSV
                    </label>
                    <button
                      type="button"
                      onClick={() => openMultiClassImportModal('matrix')}
                      className="px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
                    >
                      <Layers className="w-3.5 h-3.5" />
                      Banyak Kelas Sekaligus
                    </button>
                  </div>
                  <button
                    type="button"
                    onClick={handleImportMatrixPaste}
                    className="px-3.5 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Terapkan Impor Matriks
                  </button>
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-slate-500">
                <span>
                  {selectedMatrixIds.size > 0
                    ? `${selectedMatrixIds.size} siswa dipilih`
                    : `Leger Nilai ${matrixClass || '-'} · ${matrixSubject || '-'}`}
                </span>
                {hasMatrixSelection && (
                  <span className="text-slate-600">
                    ·{' '}
                    {matrixColumnInfo.isCustom ? (
                      <>
                        <strong className="text-indigo-700">Struktur Khusus Kelas</strong> (
                        <span className="tabular-nums">{activeMatrixExamTypes.length}</span> kolom
                        {matrixColumnInfo.config?.ownerName
                          ? ` · ${matrixColumnInfo.config.ownerName}`
                          : ''}
                        )
                      </>
                    ) : (
                      <>
                        Standar Sekolah (
                        <span className="tabular-nums">{activeMatrixExamTypes.length}</span> kolom)
                      </>
                    )}
                  </span>
                )}
                {assignedMatrixTeachers.length > 0 && (
                  <span className="text-slate-600">
                    · Pengampu: <strong>{assignedMatrixTeachers.map((t) => t.name).join(', ')}</strong>
                  </span>
                )}
                {hasMatrixSelection && !canEditMatrix && (
                  <span className="text-slate-600 font-semibold">· Mode Baca-Saja</span>
                )}
              </div>
              <TableExportToolbar
                selectedCount={selectedMatrixIds.size}
                onDeleteSelected={canEditMatrix ? handleDeleteMatrixSelected : undefined}
                onDownloadTemplate={
                  canEditMatrix && hasMatrixSelection ? handleDownloadMatrixTemplate : undefined
                }
                onExportXlsx={() => {
                  const { headers, rows } = buildMatrixDataset();
                  exportRowsToXlsx(`Matriks ${matrixClass}`, headers, rows, `Matriks_Nilai_${matrixClass}_${matrixSubject}.xlsx`);
                  onToast('success', 'Matriks nilai diekspor ke XLSX.');
                }}
                onExportXls={() => {
                  const { headers, rows } = buildMatrixDataset();
                  exportRowsToXls(`Matriks ${matrixClass}`, headers, rows, `Matriks_Nilai_${matrixClass}_${matrixSubject}.xls`);
                  onToast('success', 'Matriks nilai diekspor ke XLS.');
                }}
                onExportWord={(cfg) => {
                  const { headers, rows } = buildMatrixDataset();
                  exportDatasetToWordDoc({
                    db,
                    title: `MATRIKS NILAI SISWA KELAS ${matrixClass}`,
                    subtitle: `${matrixSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Matriks_Nilai_${matrixClass}_${matrixSubject}.doc`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen Word (.doc) Matriks Nilai diunduh.');
                }}
                onExportPdf={(cfg) => {
                  const { headers, rows } = buildMatrixDataset();
                  exportDatasetToPdf({
                    db,
                    title: `MATRIKS NILAI SISWA KELAS ${matrixClass}`,
                    subtitle: `${matrixSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    filename: `Matriks_Nilai_${matrixClass}_${matrixSubject}.pdf`,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('success', 'Dokumen PDF Matriks Nilai diunduh.');
                }}
                onPrint={(cfg) => {
                  const { headers, rows } = buildMatrixDataset();
                  printDatasetExact({
                    db,
                    title: `MATRIKS NILAI SISWA KELAS ${matrixClass}`,
                    subtitle: `${matrixSubject} · TA ${session.academicYear} · Semester ${session.semester}`,
                    headers,
                    rows,
                    orientation: cfg.orientation,
                    paperSize: cfg.paperSize,
                  });
                  onToast('info', `Menyiapkan tampilan cetak matriks nilai ${matrixClass}...`);
                }}
              />
            </div>
          </div>

          {/* Daftar Riwayat Matriks Nilai Tersimpan per Kelas */}
          {savedMatricesSummary.length > 0 && (
            <div className="px-4 sm:px-5 py-3 bg-slate-50/70 border-b border-slate-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <p className="text-xs font-semibold text-slate-700">
                  Riwayat Matriks Khusus per Kelas (<span className="tabular-nums">{savedMatricesSummary.length}</span>)
                </p>
                <span className="text-[11px] text-slate-500">
                  Klik salah satu untuk membuka &amp; mengedit kolom penilaian kelas tersebut
                </span>
              </div>
              <div className="flex items-stretch gap-2 overflow-x-auto pb-1 no-scrollbar">
                {savedMatricesSummary.map((m) => {
                  const isActive =
                    m.className === matrixClass &&
                    m.subject.trim().toLowerCase() === matrixSubject.trim().toLowerCase();
                  return (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => {
                        if (isActive) return;
                        confirmDiscardGradesIfDirty(
                          matrixDirty,
                          () => setMatrixDirty(false),
                          'Matriks Nilai',
                          () => {
                            setMatrixClass(m.className);
                            setMatrixSubject(m.subject);
                          }
                        );
                      }}
                      className={`text-left px-3 py-2 rounded-lg border transition-colors min-w-[210px] max-w-[270px] shrink-0 ${
                        isActive
                          ? 'border-indigo-500 bg-indigo-50/80 text-slate-900'
                          : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50 text-slate-800'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-xs font-bold truncate">
                          {m.className} · {m.subject}
                        </span>
                        <span className="text-[11px] font-semibold text-indigo-700 tabular-nums shrink-0">
                          {m.examTypes.length} kolom
                        </span>
                      </div>
                      <p className="text-[11px] text-slate-600 truncate mt-0.5">
                        {m.examTypes.join(' · ')}
                      </p>
                      <p className="text-[10px] text-slate-500 truncate mt-0.5 tabular-nums">
                        {m.ownerName} · {m.filledCount} nilai tersimpan
                      </p>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Toolbar Atur Kolom Matriks Kelas Ini */}
          {hasMatrixSelection && canEditMatrix && (
            <div className="px-4 sm:px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-3">
              <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5">
                <div className="flex flex-wrap items-center gap-2 flex-1 min-w-0">
                  <div className="flex items-center gap-1.5 flex-1 min-w-[210px] max-w-md">
                    <input
                      type="text"
                      value={newColumnName}
                      onChange={(e) => setNewColumnName(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          handleAddMatrixColumn();
                        }
                      }}
                      maxLength={64}
                      placeholder={`Tambah kolom khusus ${matrixClass} (mis. Kuis 1, Proyek)...`}
                      aria-label="Nama kolom matriks baru"
                      className="w-full px-3 py-2 text-xs border border-slate-200 bg-white rounded-lg focus:outline-none focus:border-indigo-600"
                    />
                    <button
                      type="button"
                      onClick={handleAddMatrixColumn}
                      className="app-pressable min-h-[38px] px-3 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Tambah Kolom
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setShowColumnManager((prev) => !prev)}
                    className={`app-pressable min-h-[38px] px-3 py-1.5 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors ${
                      showColumnManager
                        ? 'border-indigo-500 bg-indigo-50 text-indigo-700'
                        : 'border-slate-200 bg-white hover:bg-slate-100 text-slate-700'
                    }`}
                  >
                    <Columns3 className="w-3.5 h-3.5" />
                    Kelola Kolom ({activeMatrixExamTypes.length})
                  </button>

                  {matrixColumnInfo.isCustom && matrixColumnInfo.config && (
                    <button
                      type="button"
                      onClick={handleResetMatrixToDefault}
                      className="app-pressable min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-rose-50 hover:border-rose-200 text-slate-700 hover:text-rose-700 text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      Reset Standar Sekolah
                    </button>
                  )}
                </div>
              </div>

              {showColumnManager && (
                <div className="p-3.5 rounded-xl bg-white border border-slate-200 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <p className="text-xs font-semibold text-slate-800">
                      Susunan Kolom Penilaian: {matrixClass} · {matrixSubject}
                    </p>
                    <span className="text-[11px] text-slate-500">
                      Ubah nama, geser urutan, atau hapus kolom tanpa memengaruhi kelas lain
                    </span>
                  </div>

                  <div className="divide-y divide-slate-100 border border-slate-200 rounded-lg overflow-hidden">
                    {activeMatrixExamTypes.map((col, idx) => {
                      const subjLower = matrixSubject.trim().toLowerCase();
                      const colScoreCount = grades.filter(
                        (g) =>
                          g.academicYear === session.academicYear &&
                          g.semester === session.semester &&
                          g.className === matrixClass &&
                          g.subject.trim().toLowerCase() === subjLower &&
                          g.examType === col &&
                          g.score !== null
                      ).length;
                      const isEditing = editingColName === col;

                      return (
                        <div
                          key={col}
                          className="px-3 py-2 bg-white flex flex-wrap items-center justify-between gap-2"
                        >
                          <div className="flex items-center gap-2 min-w-0 flex-1">
                            <span className="text-xs font-mono-tabular text-slate-400 w-5 shrink-0">
                              {idx + 1}.
                            </span>
                            {isEditing ? (
                              <div className="flex items-center gap-1.5 flex-1 max-w-xs">
                                <input
                                  type="text"
                                  value={editingColValue}
                                  onChange={(e) => setEditingColValue(e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      handleCommitRenameMatrixColumn();
                                    } else if (e.key === 'Escape') {
                                      setEditingColName(null);
                                      setEditingColValue('');
                                    }
                                  }}
                                  maxLength={64}
                                  autoFocus
                                  aria-label={`Ubah nama kolom ${col}`}
                                  className="w-full px-2.5 py-1 text-xs border border-indigo-400 rounded focus:outline-none"
                                />
                                <button
                                  type="button"
                                  onClick={handleCommitRenameMatrixColumn}
                                  title="Simpan nama kolom"
                                  className="p-1.5 rounded bg-indigo-600 text-white hover:bg-indigo-700 shrink-0"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingColName(null);
                                    setEditingColValue('');
                                  }}
                                  title="Batal"
                                  className="p-1.5 rounded border border-slate-200 text-slate-600 hover:bg-slate-100 shrink-0"
                                >
                                  <X className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            ) : (
                              <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 min-w-0">
                                <span className="text-xs font-semibold text-slate-800 truncate">
                                  {col}
                                </span>
                                <span className="text-[11px] text-slate-500 tabular-nums">
                                  · {colScoreCount} nilai terisi
                                </span>
                              </div>
                            )}
                          </div>

                          {!isEditing && (
                            <div className="flex items-center gap-1 shrink-0">
                              <button
                                type="button"
                                disabled={idx === 0}
                                onClick={() => handleMoveMatrixColumn(idx, -1)}
                                title="Geser ke kiri"
                                aria-label={`Geser ${col} ke kiri`}
                                className="p-1.5 rounded border border-slate-200 text-slate-600 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed"
                              >
                                <ArrowLeft className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                disabled={idx === activeMatrixExamTypes.length - 1}
                                onClick={() => handleMoveMatrixColumn(idx, 1)}
                                title="Geser ke kanan"
                                aria-label={`Geser ${col} ke kanan`}
                                className="p-1.5 rounded border border-slate-200 text-slate-600 hover:bg-slate-100 disabled:opacity-35 disabled:cursor-not-allowed"
                              >
                                <ArrowRight className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  setEditingColName(col);
                                  setEditingColValue(col);
                                }}
                                title="Ubah nama kolom"
                                aria-label={`Ubah nama kolom ${col}`}
                                className="p-1.5 rounded border border-slate-200 text-slate-600 hover:bg-indigo-50 hover:text-indigo-700 hover:border-indigo-200"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                disabled={activeMatrixExamTypes.length <= 1}
                                onClick={() => handleRemoveMatrixColumn(col)}
                                title="Hapus kolom"
                                aria-label={`Hapus kolom ${col}`}
                                className="p-1.5 rounded border border-rose-200 text-rose-700 hover:bg-rose-50 disabled:opacity-35 disabled:cursor-not-allowed"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>

                  {otherMatricesForCopy.length > 0 && (
                    <div className="pt-2 border-t border-slate-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
                      <span className="text-xs text-slate-600">
                        Salin struktur kolom dari kelas lain:
                      </span>
                      <div className="flex items-center gap-2">
                        <select
                          value={copySourceMatrixId}
                          onChange={(e) => setCopySourceMatrixId(e.target.value)}
                          aria-label="Pilih kelas sumber struktur kolom"
                          className="px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                        >
                          <option value="">--Pilih Matriks Kelas Lain--</option>
                          {otherMatricesForCopy.map((m) => (
                            <option key={m.id} value={m.id}>
                              {m.className} · {m.subject} ({m.examTypes.length} kolom)
                            </option>
                          ))}
                        </select>
                        <button
                          type="button"
                          disabled={!copySourceMatrixId}
                          onClick={handleCopyMatrixStructure}
                          className="app-pressable px-3 py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 disabled:opacity-50"
                        >
                          <Copy className="w-3.5 h-3.5" />
                          Terapkan
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          {matrixDirty && hasMatrixSelection && matrixStudents.length > 0 && (
            <div className="px-4 sm:px-5 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 text-xs text-amber-900">
              <span>
                <strong>Perubahan matriks nilai belum disimpan.</strong> Klik <strong>Simpan Matriks</strong> sebelum berpindah kelas, mapel, atau menu.
              </span>
              {canEditMatrix && (
                <button
                  type="button"
                  onClick={handleSaveMatrix}
                  className="app-pressable min-h-[36px] px-3 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 self-start sm:self-auto shrink-0"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Sekarang
                </button>
              )}
            </div>
          )}

          <div className="sm:hidden px-4 py-1.5 bg-indigo-50/70 border-b border-indigo-100 text-[11px] font-medium text-indigo-700">
            Geser tabel ke kiri/kanan untuk melihat seluruh jenis ujian.
          </div>
          <div className="overflow-x-auto max-h-[460px] table-scroll">
            <table className="w-full text-left border-collapse text-xs sm:text-sm">
              <thead className="sticky top-0 z-20 bg-slate-100 text-slate-700 text-xs font-semibold border-b border-slate-200">
                <tr>
                  <th className="sticky left-0 z-30 bg-slate-100 px-1.5 sm:px-3 py-3 w-9 sm:w-10 text-center border-r border-slate-200">
                    <input
                      type="checkbox"
                      checked={
                        matrixStudents.length > 0 &&
                        matrixStudents.every((s) => selectedMatrixIds.has(s.id))
                      }
                      onChange={toggleSelectAllMatrix}
                      aria-label="Pilih semua siswa matriks"
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                    />
                  </th>
                  <th className="px-2 sm:px-3 py-3 w-8 sm:w-10 text-center">No</th>
                  <th className="sticky left-9 sm:left-10 z-30 bg-slate-100 px-2 sm:px-3 py-3 min-w-[122px] max-w-[136px] sm:min-w-[175px] sm:max-w-none border-r border-slate-200">
                    Nama Siswa
                  </th>
                  <th className="px-3 py-3 whitespace-nowrap">NIS</th>
                  <th className="px-3 py-3 whitespace-nowrap">NISN</th>
                  {activeMatrixExamTypes.map((ex) => (
                    <th key={ex} className="px-2.5 py-3 text-center whitespace-nowrap min-w-[82px]">
                      {ex}
                    </th>
                  ))}
                  <th className="px-3 py-3 text-right whitespace-nowrap border-l border-slate-200 bg-slate-100">
                    Rata-rata
                  </th>
                  <th className="px-3 py-3 text-left whitespace-nowrap bg-slate-100">
                    Status (KKM 75)
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {!hasMatrixSelection ? (
                  <tr>
                    <td
                      colSpan={7 + activeMatrixExamTypes.length}
                      className="px-4 py-10 text-center text-sm text-slate-500"
                    >
                      Silakan pilih Kelas dan Mata Pelajaran terlebih dahulu untuk melihat matriks nilai.
                    </td>
                  </tr>
                ) : matrixStudents.length === 0 ? (
                  <tr>
                    <td
                      colSpan={7 + activeMatrixExamTypes.length}
                      className="px-4 py-10 text-center text-sm text-slate-500"
                    >
                      Belum ada siswa di kelas {matrixClass}.
                    </td>
                  </tr>
                ) : (
                  matrixStudents.map((st, idx) => {
                    const numericVals: number[] = [];
                    activeMatrixExamTypes.forEach((ex) => {
                      const raw = matrixDraft[`${st.id}__${ex}`] ?? '';
                      if (raw.trim() !== '') {
                        const num = Number(raw);
                        if (!Number.isNaN(num)) numericVals.push(num);
                      }
                    });
                    const avg =
                      numericVals.length > 0
                        ? numericVals.reduce((a, b) => a + b, 0) / numericVals.length
                        : null;
                    const statusLabel =
                      avg === null ? 'Belum ada nilai' : avg >= 75 ? 'Tuntas' : 'Remedial';
                    const statusClass =
                      avg === null
                        ? 'text-slate-400'
                        : avg >= 75
                        ? 'text-emerald-700 font-semibold'
                        : 'text-rose-700 font-semibold';
                    const checked = selectedMatrixIds.has(st.id);

                    return (
                      <tr key={st.id} className={`hover:bg-slate-50/70 ${checked ? 'bg-indigo-50/40' : ''}`}>
                        <td className="sticky left-0 z-10 bg-white px-1.5 sm:px-3 py-2 text-center border-r border-slate-200">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSelectMatrix(st.id)}
                            aria-label={`Pilih ${st.name}`}
                            className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                          />
                        </td>
                        <td className="px-2 sm:px-3 py-2 text-center text-xs text-slate-500 tabular-nums">
                          {idx + 1}
                        </td>
                        <td className="sticky left-9 sm:left-10 z-10 bg-white px-2 sm:px-3 py-2 font-medium text-slate-900 min-w-[122px] max-w-[136px] sm:min-w-[175px] sm:max-w-none border-r border-slate-200">
                          <button
                            type="button"
                            onClick={() => setDetailStudent(st)}
                            title="Klik untuk melihat detail informasi siswa"
                            className="text-left font-medium text-slate-900 hover:text-indigo-600 hover:underline cursor-pointer block truncate max-w-full sm:inline"
                          >
                            {st.name}
                          </button>
                          {st.className !== matrixClass && (
                            <span className="mt-0.5 sm:mt-0 sm:ml-1.5 inline-block px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                              Asal: {st.className}
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nis}
                        </td>
                        <td className="px-3 py-2 text-xs font-mono-tabular text-slate-600 whitespace-nowrap">
                          {st.nisn || '-'}
                        </td>
                        {activeMatrixExamTypes.map((ex) => (
                          <td key={ex} className="px-1.5 py-1.5 text-center">
                            <input
                              type="number"
                              min={0}
                              max={100}
                              disabled={!canEditMatrix}
                              value={matrixDraft[`${st.id}__${ex}`] ?? ''}
                              onChange={(e) => handleMatrixCellChange(st.id, ex, e.target.value)}
                              placeholder="-"
                              aria-label={`Nilai ${ex} untuk ${st.name}`}
                              className="ledger-cell-input w-16 px-2 py-1.5 text-center text-xs font-mono-tabular border border-slate-200 rounded bg-white focus:outline-none focus:ring-2 focus:ring-indigo-600/20 focus:border-indigo-600 disabled:bg-slate-100 disabled:text-slate-600 disabled:cursor-not-allowed"
                            />
                          </td>
                        ))}
                        <td className="px-3 py-2 text-right font-mono-tabular font-bold text-slate-900 border-l border-slate-200 whitespace-nowrap">
                          {avg !== null ? avg.toFixed(1) : '-'}
                        </td>
                        <td className={`px-3 py-2 text-xs whitespace-nowrap ${statusClass}`}>
                          {statusLabel}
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

      <StudentDetailModal
        student={detailStudent}
        db={db}
        onClose={() => setDetailStudent(null)}
      />

      <FormModal
        open={multiImportOpen}
        title="Impor & Template Nilai Banyak Kelas Sekaligus"
        subtitle={`TA ${session.academicYear} · Semester ${session.semester} — Unduh 1 template gabungan atau unggah file Excel/CSV (1 sheet kolom Kelas maupun multi-sheet per kelas)`}
        maxWidthClass="max-w-3xl"
        onClose={() => setMultiImportOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label
                htmlFor="multi-grd-subj"
                className="block text-[11px] font-semibold text-slate-600 mb-1"
              >
                Mata Pelajaran
              </label>
              <select
                id="multi-grd-subj"
                value={multiSubject}
                onChange={(e) => handleMultiSubjectChange(e.target.value)}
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
                Jenis Penilaian
              </span>
              <div className="grid grid-cols-3 gap-1 p-1 rounded-lg bg-slate-100 border border-slate-200">
                <button
                  type="button"
                  onClick={() => setMultiMode('exam')}
                  className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    multiMode === 'exam'
                      ? 'bg-white text-indigo-700 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Jenis Ujian
                </button>
                <button
                  type="button"
                  onClick={() => setMultiMode('daily')}
                  className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    multiMode === 'daily'
                      ? 'bg-white text-indigo-700 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Harian
                </button>
                <button
                  type="button"
                  onClick={() => setMultiMode('matrix')}
                  className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                    multiMode === 'matrix'
                      ? 'bg-white text-indigo-700 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Matriks
                </button>
              </div>
            </div>
          </div>

          {multiMode === 'exam' && (
            <div>
              <label
                htmlFor="multi-grd-exam"
                className="block text-[11px] font-semibold text-slate-600 mb-1"
              >
                Jenis Ujian
              </label>
              <select
                id="multi-grd-exam"
                value={multiExamType}
                onChange={(e) => setMultiExamType(e.target.value)}
                className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
              >
                <option value="">--Pilih Jenis Ujian--</option>
                {multiExamTypeOptions.map((ex) => (
                  <option key={ex} value={ex}>
                    {ex}
                  </option>
                ))}
              </select>
            </div>
          )}

          {multiMode === 'daily' && (
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label
                  htmlFor="multi-grd-date"
                  className="block text-[11px] font-semibold text-slate-600 mb-1"
                >
                  Tanggal Penilaian Harian
                </label>
                <input
                  id="multi-grd-date"
                  type="date"
                  value={multiDailyDate}
                  onChange={(e) => setMultiDailyDate(e.target.value)}
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
              <div>
                <label
                  htmlFor="multi-grd-label"
                  className="block text-[11px] font-semibold text-slate-600 mb-1"
                >
                  Kegiatan / Materi (Opsional)
                </label>
                <input
                  id="multi-grd-label"
                  type="text"
                  maxLength={40}
                  value={multiDailyLabel}
                  onChange={(e) => setMultiDailyLabel(e.target.value)}
                  placeholder="Mis. Kuis 1 / Tugas / Praktik"
                  className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                />
              </div>
            </div>
          )}

          {multiMode === 'matrix' && (
            <div className="px-3 py-2.5 rounded-lg bg-indigo-50/70 border border-indigo-200 text-xs text-indigo-900">
              <strong>Kolom Matriks Terdeteksi:</strong>{' '}
              <span>{multiUnionMatrixExamTypes.join(', ')}</span>
              <span className="block text-[11px] text-indigo-700 mt-0.5">
                Menyesuaikan kolom matriks masing-masing kelas yang dipilih.
              </span>
            </div>
          )}

          <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-xs font-semibold text-slate-700">
                Kelas yang Diikutsertakan ({multiActiveSelectedClasses.length}/
                {multiEditableClasses.length})
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setMultiSelectedClasses(multiEditableClasses)}
                  className="text-[11px] font-semibold text-indigo-700 hover:underline"
                >
                  Pilih Semua
                </button>
                <span className="text-slate-300">·</span>
                <button
                  type="button"
                  onClick={() => setMultiSelectedClasses([])}
                  className="text-[11px] font-semibold text-slate-600 hover:underline"
                >
                  Kosongkan
                </button>
              </div>
            </div>

            {multiEditableClasses.length === 0 ? (
              <p className="text-xs text-amber-700">
                Tidak ada kelas yang dapat diedit untuk mata pelajaran yang dipilih.
              </p>
            ) : (
              <div className="flex flex-wrap gap-1.5 max-h-36 overflow-y-auto py-0.5">
                {multiEditableClasses.map((cls) => {
                  const checked = multiActiveSelectedClasses.includes(cls);
                  const studentCount = (multiStudentsByClass.get(cls) || []).length;
                  return (
                    <button
                      key={cls}
                      type="button"
                      onClick={() => toggleMultiClassItem(cls)}
                      className={`px-2.5 py-1 rounded-lg border text-xs font-semibold transition-colors inline-flex items-center gap-1.5 ${
                        checked
                          ? 'bg-indigo-600 border-indigo-600 text-white'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span>{cls}</span>
                      <span
                        className={`text-[10px] tabular-nums ${
                          checked ? 'text-white/85' : 'text-slate-400'
                        }`}
                      >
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
              onClick={handleDownloadMultiClassTemplate}
              disabled={!multiSubject || multiActiveSelectedClasses.length === 0}
              className="app-pressable min-h-[42px] sm:min-h-0 px-3.5 py-2 rounded-lg border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-xs font-semibold text-emerald-800 inline-flex items-center gap-1.5 whitespace-nowrap disabled:opacity-50"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              Unduh Template {multiActiveSelectedClasses.length} Kelas (.xlsx)
            </button>

            <div>
              <input
                ref={multiFileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportMultiClassFile}
                className="hidden"
                id="multi-class-grade-file-upload"
              />
              <label
                htmlFor="multi-class-grade-file-upload"
                className="app-pressable min-h-[42px] sm:min-h-0 cursor-pointer px-3.5 py-2 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 text-xs font-semibold text-indigo-700 inline-flex items-center gap-1.5 whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                Unggah Excel / CSV
              </label>
            </div>
          </div>

          <div className="space-y-1.5">
            <p className="text-xs text-slate-600">
              Atau tempel langsung baris data lintas kelas dari Excel (contoh kolom:{' '}
              <strong>
                {multiMode === 'matrix'
                  ? `Kelas, NIS, Nama Siswa, ${multiUnionMatrixExamTypes.slice(0, 3).join(', ')}`
                  : 'Kelas, NIS, Nama Siswa (opsional), Nilai (0–100), Catatan'}
              </strong>
              ):
            </p>
            <textarea
              rows={4}
              value={multiPasteText}
              onChange={(e) => setMultiPasteText(e.target.value)}
              placeholder={
                multiMode === 'matrix'
                  ? 'Contoh:\nX-A\t25001\t85\t88\nX-B\t25037\t90\t86'
                  : 'Contoh:\nX-A\t25001\t88\tSangat baik\nX-B\t25037\t84\tTuntas'
              }
              className="w-full px-3 py-2 text-xs font-mono-tabular border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
            />
          </div>

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setMultiImportOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Tutup
            </button>
            <button
              type="button"
              onClick={handleImportMultiClassPaste}
              disabled={!multiSubject || multiEditableClasses.length === 0}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto disabled:opacity-50"
            >
              <Plus className="w-4 h-4" />
              Terapkan Impor Banyak Kelas
            </button>
          </div>
        </div>
      </FormModal>

      <FormModal
        open={moveSubjectOpen}
        title="Edit / Pindahkan Mata Pelajaran Nilai"
        subtitle={`TA ${session.academicYear} · Semester ${session.semester} — Koreksi nilai yang salah input ke mata pelajaran yang benar`}
        maxWidthClass="max-w-2xl"
        onClose={() => setMoveSubjectOpen(false)}
      >
        <div className="p-4 sm:p-5 space-y-4">
          {(dailyDirty || examDirty || matrixDirty) && (
            <div className="px-3 py-2.5 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900">
              Ada perubahan nilai di tabel yang belum disimpan. Simpan terlebih dahulu bila ingin ikut dipindahkan, atau proses ini hanya memindahkan nilai yang sudah tersimpan.
            </div>
          )}

          {moveTargetSubjectOptions.length === 0 ? (
            <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 text-xs sm:text-sm text-slate-700 space-y-1">
              <p className="font-semibold text-slate-900">
                Belum ada mata pelajaran tujuan lain yang tersedia.
              </p>
              <p className="text-xs text-slate-600">
                Akun Anda saat ini hanya terhubung ke 1 mata pelajaran. Jika Anda tidak sengaja mengisi nilai ke mata pelajaran lain, silakan hubungi Admin agar memindahkannya melalui akun Admin.
              </p>
            </div>
          ) : (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label
                    htmlFor="move-src-subj"
                    className="block text-[11px] font-semibold text-slate-600 mb-1"
                  >
                    Mapel Asal (Yang Salah Input)
                  </label>
                  <select
                    id="move-src-subj"
                    value={moveSourceSubject}
                    onChange={(e) => handleMoveSourceSubjectChange(e.target.value)}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Mapel Asal--</option>
                    {moveSourceSubjectOptions.map((opt) => (
                      <option key={opt.name} value={opt.name}>
                        {opt.name} ({opt.count} nilai)
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label
                    htmlFor="move-tgt-subj"
                    className="block text-[11px] font-semibold text-slate-600 mb-1"
                  >
                    Mapel Tujuan (Yang Benar)
                  </label>
                  <select
                    id="move-tgt-subj"
                    value={moveTargetSubject}
                    onChange={(e) => setMoveTargetSubject(e.target.value)}
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    <option value="">--Pilih Mapel Tujuan--</option>
                    {moveTargetSubjectOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="space-y-2">
                <span className="block text-[11px] font-semibold text-slate-600">
                  Nilai yang Dipindahkan
                </span>
                <div className="grid grid-cols-3 gap-1 p-1 rounded-lg bg-slate-100 border border-slate-200">
                  <button
                    type="button"
                    onClick={() => handleMoveScopeModeChange('all')}
                    className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      moveScopeMode === 'all'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Semua Nilai ({moveSourceGrades.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => handleMoveScopeModeChange('exam')}
                    className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      moveScopeMode === 'exam'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    1 Jenis Ujian
                  </button>
                  <button
                    type="button"
                    onClick={() => handleMoveScopeModeChange('daily')}
                    className={`px-2 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                      moveScopeMode === 'daily'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    1 Sesi Harian
                  </button>
                </div>

                {moveScopeMode === 'exam' && (
                  <select
                    value={moveSelectedExamType}
                    onChange={(e) => {
                      const nextEx = e.target.value;
                      setMoveSelectedExamType(nextEx);
                      const clsList = Array.from(
                        new Set(
                          moveSourceGrades
                            .filter((g) => g.examType === nextEx)
                            .map((g) => g.className)
                        )
                      ).sort(compareClassNames);
                      setMoveSelectedClasses(clsList);
                    }}
                    aria-label="Pilih jenis ujian yang dipindahkan"
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    {moveAvailableExamTypes.length === 0 ? (
                      <option value="">Belum ada nilai ujian pada mapel asal</option>
                    ) : (
                      moveAvailableExamTypes.map((item) => (
                        <option key={item.examType} value={item.examType}>
                          {item.examType} ({item.count} nilai)
                        </option>
                      ))
                    )}
                  </select>
                )}

                {moveScopeMode === 'daily' && (
                  <select
                    value={moveSelectedDailyKey}
                    onChange={(e) => {
                      const nextKey = e.target.value;
                      setMoveSelectedDailyKey(nextKey);
                      const clsList = Array.from(
                        new Set(
                          moveSourceGrades
                            .filter((g) => g.examType === nextKey)
                            .map((g) => g.className)
                        )
                      ).sort(compareClassNames);
                      setMoveSelectedClasses(clsList);
                    }}
                    aria-label="Pilih sesi nilai harian yang dipindahkan"
                    className="w-full px-3 py-2 text-xs sm:text-sm border border-slate-200 rounded-lg bg-white focus:outline-none focus:border-indigo-600"
                  >
                    {moveAvailableDailyKeys.length === 0 ? (
                      <option value="">Belum ada nilai harian pada mapel asal</option>
                    ) : (
                      moveAvailableDailyKeys.map((item) => (
                        <option key={item.examType} value={item.examType}>
                          {item.label} ({item.count} nilai)
                        </option>
                      ))
                    )}
                  </select>
                )}
              </div>

              <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-700">
                    Pilih Kelas ({moveActiveClassSet.size}/{moveClassCandidates.length})
                  </span>
                  {moveClassCandidates.length > 0 && (
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          setMoveSelectedClasses(
                            moveClassCandidates
                              .filter((c) => c.canMoveToTarget)
                              .map((c) => c.className)
                          )
                        }
                        className="text-[11px] font-semibold text-indigo-700 hover:underline"
                      >
                        Pilih Semua
                      </button>
                      <span className="text-slate-300">·</span>
                      <button
                        type="button"
                        onClick={() => setMoveSelectedClasses([])}
                        className="text-[11px] font-semibold text-slate-600 hover:underline"
                      >
                        Kosongkan
                      </button>
                    </div>
                  )}
                </div>

                {moveClassCandidates.length === 0 ? (
                  <p className="text-xs text-slate-500">
                    Belum ada nilai tersimpan pada mapel dan cakupan ini.
                  </p>
                ) : (
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto py-0.5">
                    {moveClassCandidates.map((item) => {
                      const checked = moveSelectedClasses.includes(item.className);
                      return (
                        <button
                          key={item.className}
                          type="button"
                          disabled={!item.canMoveToTarget}
                          onClick={() => toggleMoveClassItem(item.className)}
                          title={
                            item.canMoveToTarget
                              ? `${item.count} nilai siap dipindah`
                              : `Anda tidak memiliki izin menulis ke ${moveTargetSubject} di kelas ${item.className}`
                          }
                          className={`px-2.5 py-1 rounded-lg border text-xs font-semibold transition-colors inline-flex items-center gap-1.5 disabled:opacity-45 disabled:cursor-not-allowed ${
                            checked && item.canMoveToTarget
                              ? 'bg-indigo-600 border-indigo-600 text-white'
                              : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                          }`}
                        >
                          <span>{item.className}</span>
                          <span
                            className={`text-[10px] tabular-nums ${
                              checked && item.canMoveToTarget ? 'text-white/85' : 'text-slate-400'
                            }`}
                          >
                            ({item.count})
                          </span>
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>

              <div className="space-y-2 text-xs text-slate-700">
                {moveCheckedStudentIds.length > 0 && (
                  <label className="flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={moveOnlyCheckedStudents}
                      onChange={(e) => setMoveOnlyCheckedStudents(e.target.checked)}
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                    />
                    <span>
                      Hanya pindahkan <strong>{moveCheckedStudentIds.length} siswa</strong> yang sedang dicentang pada tabel
                    </span>
                  </label>
                )}

                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={moveDeleteSource}
                    onChange={(e) => setMoveDeleteSource(e.target.checked)}
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    Kosongkan/hapus nilai pada mapel asal (<strong>{moveSourceSubject || '-'}</strong>) setelah dipindah
                  </span>
                </label>

                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={moveOverwriteExisting}
                    onChange={(e) => setMoveOverwriteExisting(e.target.checked)}
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
                  />
                  <span>
                    Timpa jika siswa sudah memiliki nilai di mapel tujuan (<strong>{moveTargetSubject || '-'}</strong>)
                  </span>
                </label>
              </div>

              <div className="p-3 rounded-lg bg-indigo-50/70 border border-indigo-200 text-xs text-indigo-950 space-y-1">
                <p>
                  <strong>Ringkasan Pemindahan:</strong>{' '}
                  <span className="tabular-nums font-bold">{movePreviewStats.processCount}</span> dari{' '}
                  <span className="tabular-nums">{movePreviewStats.totalMatched}</span> nilai akan{' '}
                  {moveDeleteSource ? 'dipindahkan' : 'disalin'} ke{' '}
                  <strong>{moveTargetSubject || '-'}</strong>.
                </p>
                {movePreviewStats.conflictCount > 0 && (
                  <p className="text-[11px] text-amber-800">
                    {moveOverwriteExisting
                      ? `${movePreviewStats.conflictCount} nilai yang sudah ada di "${moveTargetSubject}" akan ditimpa dengan nilai baru.`
                      : `${movePreviewStats.conflictCount} nilai yang sudah terisi di "${moveTargetSubject}" akan dipertahankan (tidak ditimpa).`}
                  </p>
                )}
              </div>
            </>
          )}

          <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setMoveSubjectOpen(false)}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-sm font-medium text-slate-700 hover:bg-slate-50 w-full sm:w-auto justify-center"
            >
              Tutup
            </button>
            {moveTargetSubjectOptions.length > 0 && (
              <button
                type="button"
                onClick={handleExecuteMoveSubject}
                disabled={
                  !moveSourceSubject ||
                  !moveTargetSubject ||
                  moveActiveClassSet.size === 0 ||
                  movePreviewStats.totalMatched === 0
                }
                className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold transition-colors inline-flex items-center justify-center gap-1.5 whitespace-nowrap w-full sm:w-auto disabled:opacity-50"
              >
                <ArrowRightLeft className="w-4 h-4" />
                {moveDeleteSource ? 'Pindahkan Nilai' : 'Salin Nilai'} ({movePreviewStats.processCount})
              </button>
            )}
          </div>
        </div>
      </FormModal>
    </div>
  );
}
