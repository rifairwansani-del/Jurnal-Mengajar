import { DayOfWeek, EffectiveDayMode, LessonBreakSlot, LessonPeriodSlot, TeachingSchedule } from '../types';
import { compareClassNames, normalizeLessonBreakSlots, normalizeLessonPeriodSlots } from './portalHelpers';

export const MATRIX_DAYS_5: DayOfWeek[] = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat'];
export const MATRIX_DAYS_6: DayOfWeek[] = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

export const DAY_SHORT_CODE: Record<DayOfWeek, string> = {
  Senin: 'SN',
  Selasa: 'SL',
  Rabu: 'RB',
  Kamis: 'KM',
  Jumat: 'JM',
  Sabtu: 'SB',
};

const DEFAULT_SLOT_TIMES: Record<number, string> = {
  1: '07:00 - 07:45',
  2: '07:45 - 08:30',
  3: '08:30 - 09:15',
  4: '09:15 - 10:00',
  5: '10:20 - 11:05',
  6: '11:05 - 11:50',
  7: '12:30 - 13:15',
  8: '13:15 - 14:00',
  9: '14:00 - 14:45',
  10: '14:45 - 15:30',
  11: '15:30 - 16:15',
  12: '16:15 - 17:00',
};

export interface SubjectAccentPalette {
  bg: string;
  border: string;
  topBar: string;
  badgeBg: string;
  badgeText: string;
  titleColor: string;
  subColor: string;
  pdfFill: [number, number, number];
  pdfAccent: [number, number, number];
  pdfText: [number, number, number];
}

const SUBJECT_PALETTES: SubjectAccentPalette[] = [
  {
    bg: '#eef2ff',
    border: '#c7d2fe',
    topBar: '#4f46e5',
    badgeBg: '#e0e7ff',
    badgeText: '#3730a3',
    titleColor: '#1e1b4b',
    subColor: '#4338ca',
    pdfFill: [238, 242, 255],
    pdfAccent: [79, 70, 229],
    pdfText: [30, 27, 75],
  },
  {
    bg: '#ecfdf5',
    border: '#a7f3d0',
    topBar: '#059669',
    badgeBg: '#d1fae5',
    badgeText: '#065f46',
    titleColor: '#022c22',
    subColor: '#047857',
    pdfFill: [236, 253, 245],
    pdfAccent: [5, 150, 105],
    pdfText: [2, 44, 34],
  },
  {
    bg: '#f0f9ff',
    border: '#bae6fd',
    topBar: '#0284c7',
    badgeBg: '#e0f2fe',
    badgeText: '#075985',
    titleColor: '#082f49',
    subColor: '#0369a1',
    pdfFill: [240, 249, 255],
    pdfAccent: [2, 132, 199],
    pdfText: [8, 47, 73],
  },
  {
    bg: '#fffbeb',
    border: '#fde68a',
    topBar: '#d97706',
    badgeBg: '#fef3c7',
    badgeText: '#92400e',
    titleColor: '#451a03',
    subColor: '#b45309',
    pdfFill: [255, 251, 235],
    pdfAccent: [217, 119, 6],
    pdfText: [69, 26, 3],
  },
  {
    bg: '#f5f3ff',
    border: '#ddd6fe',
    topBar: '#7c3aed',
    badgeBg: '#ede9fe',
    badgeText: '#5b21b6',
    titleColor: '#2e1065',
    subColor: '#6d28d9',
    pdfFill: [245, 243, 255],
    pdfAccent: [124, 58, 237],
    pdfText: [46, 16, 101],
  },
  {
    bg: '#fff1f2',
    border: '#fecdd3',
    topBar: '#e11d48',
    badgeBg: '#ffe4e6',
    badgeText: '#9f1239',
    titleColor: '#4c0519',
    subColor: '#be123c',
    pdfFill: [255, 241, 242],
    pdfAccent: [225, 29, 72],
    pdfText: [76, 5, 25],
  },
  {
    bg: '#f0fdfa',
    border: '#99f6e4',
    topBar: '#0d9488',
    badgeBg: '#ccfbf1',
    badgeText: '#115e59',
    titleColor: '#042f2e',
    subColor: '#0f766e',
    pdfFill: [240, 253, 250],
    pdfAccent: [13, 148, 136],
    pdfText: [4, 47, 46],
  },
  {
    bg: '#fdf4ff',
    border: '#f5d0fe',
    topBar: '#c026d3',
    badgeBg: '#fae8ff',
    badgeText: '#86198f',
    titleColor: '#4a044e',
    subColor: '#a21caf',
    pdfFill: [253, 244, 255],
    pdfAccent: [192, 38, 211],
    pdfText: [74, 4, 78],
  },
];

export const FORMAL_BW_PALETTE: SubjectAccentPalette = {
  bg: '#ffffff',
  border: '#1e293b',
  topBar: '#0f172a',
  badgeBg: '#f1f5f9',
  badgeText: '#0f172a',
  titleColor: '#000000',
  subColor: '#334155',
  pdfFill: [255, 255, 255],
  pdfAccent: [15, 23, 42],
  pdfText: [0, 0, 0],
};

export function getSubjectCode(subject: string): string {
  const clean = (subject || '').trim();
  if (!clean) return 'MAPEL';
  const words = clean
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .split(/\s+/)
    .filter(Boolean);
  if (words.length === 1) {
    return words[0].slice(0, 4).toUpperCase();
  }
  if (words.length === 2) {
    const initials = words.map((w) => w[0]).join('').toUpperCase();
    if (words[0].length >= 2) {
      return `${words[0].slice(0, 1)}${words[1].slice(0, 2)}`.toUpperCase();
    }
    return initials;
  }
  return words
    .slice(0, 4)
    .map((w) => w[0])
    .join('')
    .toUpperCase();
}

export function getSubjectAccentPalette(
  subject: string,
  subjectColorIndex?: Map<string, number>
): SubjectAccentPalette {
  const key = (subject || '').trim().toLowerCase();
  if (subjectColorIndex && subjectColorIndex.has(key)) {
    const idx = subjectColorIndex.get(key) ?? 0;
    return SUBJECT_PALETTES[idx % SUBJECT_PALETTES.length];
  }
  let hash = 0;
  for (let i = 0; i < key.length; i++) {
    hash = (hash * 31 + key.charCodeAt(i)) >>> 0;
  }
  return SUBJECT_PALETTES[hash % SUBJECT_PALETTES.length];
}

export interface ContiguousSegment {
  start: number;
  end: number;
  span: number;
}

export function parseJamKeSegments(raw: string): ContiguousSegment[] {
  const cleaned = (raw || '').trim();
  const numbers = new Set<number>();
  if (!cleaned || cleaned === '-') return [];

  const tokens = cleaned
    .split(/[,;&]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  for (const token of tokens) {
    const rangeMatch = token.match(/^(\d+)\s*[-–—]\s*(\d+)$/);
    if (rangeMatch) {
      const start = parseInt(rangeMatch[1], 10);
      const end = parseInt(rangeMatch[2], 10);
      if (start >= 1 && end >= start && end - start <= 16) {
        for (let n = start; n <= end; n++) numbers.add(n);
        continue;
      }
    }
    const singleMatch = token.match(/(\d+)/);
    if (singleMatch) {
      const num = parseInt(singleMatch[1], 10);
      if (num >= 1 && num <= 16) numbers.add(num);
    }
  }

  const sorted = Array.from(numbers).sort((a, b) => a - b);
  if (sorted.length === 0) return [];

  const segments: ContiguousSegment[] = [];
  let segStart = sorted[0];
  let segEnd = sorted[0];

  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === segEnd + 1) {
      segEnd = sorted[i];
    } else {
      segments.push({ start: segStart, end: segEnd, span: segEnd - segStart + 1 });
      segStart = sorted[i];
      segEnd = sorted[i];
    }
  }
  segments.push({ start: segStart, end: segEnd, span: segEnd - segStart + 1 });
  return segments;
}

function parseClockMinutes(timeStr: string): number | null {
  const m = timeStr.trim().match(/^(\d{1,2})[:.](\d{2})$/);
  if (!m) return null;
  const h = Number(m[1]);
  const min = Number(m[2]);
  if (h < 0 || h > 23 || min < 0 || min > 59) return null;
  return h * 60 + min;
}

function formatClockMinutes(totalMin: number): string {
  const clamped = Math.max(0, Math.min(23 * 60 + 59, Math.round(totalMin)));
  const h = Math.floor(clamped / 60);
  const m = clamped % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}

export interface PeriodColumnMeta {
  period: number;
  timeRange: string;
}

export interface MatrixSlotBlock {
  schedule: TeachingSchedule;
  startPeriod: number;
  endPeriod: number;
  span: number;
  palette: SubjectAccentPalette;
  subjectCode: string;
}

export interface MatrixGridCell {
  startPeriod: number;
  colSpan: number;
  blocks: MatrixSlotBlock[];
}

export interface DayMatrixRow {
  day: DayOfWeek;
  shortCode: string;
  cells: MatrixGridCell[];
  totalJp: number;
}

export interface ScheduleMatrixModel {
  periods: PeriodColumnMeta[];
  rows: DayMatrixRow[];
  totalJp: number;
  totalSessions: number;
  uniqueClasses: string[];
  uniqueSubjects: string[];
  uniqueTeachers: string[];
  subjectColorIndex: Map<string, number>;
  breaks: LessonBreakSlot[];
  fridayNote: string | null;
  timetableNotesLine: string | null;
}

export function buildScheduleMatrixModel(params: {
  schedules: TeachingSchedule[];
  effectiveDayMode?: EffectiveDayMode;
  minPeriodCount?: number;
  lessonPeriodSlots?: LessonPeriodSlot[];
  lessonBreakSlots?: LessonBreakSlot[];
}): ScheduleMatrixModel {
  const {
    schedules,
    effectiveDayMode = '5-hari',
    minPeriodCount = 10,
    lessonPeriodSlots,
    lessonBreakSlots,
  } = params;

  const subjectSet = new Set<string>();
  const uniqueSubjects: string[] = [];
  const subjectColorIndex = new Map<string, number>();

  const classSet = new Set<string>();
  const teacherSet = new Set<string>();

  const hasMasterSlots = Array.isArray(lessonPeriodSlots) && lessonPeriodSlots.length > 0;
  const masterSlots = hasMasterSlots ? normalizeLessonPeriodSlots(lessonPeriodSlots) : null;
  const masterBreaks = normalizeLessonBreakSlots(lessonBreakSlots);
  const masterSlotMap = new Map<number, LessonPeriodSlot>();
  if (masterSlots) {
    masterSlots.forEach((slot) => masterSlotMap.set(slot.period, slot));
  }

  const masterMaxPeriod = masterSlots ? masterSlots[masterSlots.length - 1]?.period || minPeriodCount : minPeriodCount;
  let highestPeriod = masterSlots ? masterMaxPeriod : minPeriodCount;
  const parsedSchedules = schedules.map((sch) => {
    const segments = parseJamKeSegments(sch.jamKe);
    segments.forEach((seg) => {
      if (seg.end > highestPeriod && seg.end <= 16) {
        highestPeriod = seg.end;
      }
    });
    const cleanSubj = (sch.subject || '').trim();
    if (cleanSubj) {
      const lower = cleanSubj.toLowerCase();
      if (!subjectSet.has(lower)) {
        subjectSet.add(lower);
        subjectColorIndex.set(lower, uniqueSubjects.length);
        uniqueSubjects.push(cleanSubj);
      }
    }
    if (sch.className.trim()) classSet.add(sch.className.trim());
    if (sch.teacherName.trim()) teacherSet.add(sch.teacherName.trim());
    return { schedule: sch, segments };
  });

  // Derive per-period time ranges from explicit single-period or uniform multi-period entries
  const inferredTimeMap = new Map<number, string>();
  parsedSchedules.forEach(({ schedule, segments }) => {
    if (segments.length !== 1 || !schedule.timeRange || schedule.timeRange === '-') return;
    const seg = segments[0];
    const parts = schedule.timeRange.split(/\s*[-–—]\s*/);
    if (parts.length !== 2) return;
    const startMin = parseClockMinutes(parts[0]);
    const endMin = parseClockMinutes(parts[1]);
    if (startMin === null || endMin === null || endMin <= startMin) return;

    if (seg.span === 1) {
      if (!inferredTimeMap.has(seg.start)) {
        inferredTimeMap.set(
          seg.start,
          `${formatClockMinutes(startMin)} - ${formatClockMinutes(endMin)}`
        );
      }
    } else if (seg.span > 1 && seg.span <= 4 && endMin - startMin <= seg.span * 55) {
      const perSlot = (endMin - startMin) / seg.span;
      if (perSlot >= 25 && perSlot <= 55) {
        for (let offset = 0; offset < seg.span; offset++) {
          const p = seg.start + offset;
          if (!inferredTimeMap.has(p)) {
            const s = startMin + offset * perSlot;
            const e = s + perSlot;
            inferredTimeMap.set(p, `${formatClockMinutes(s)} - ${formatClockMinutes(e)}`);
          }
        }
      }
    }
  });

  const periodCount = Math.max(
    masterSlots ? Math.min(16, masterMaxPeriod) : minPeriodCount,
    Math.min(16, highestPeriod)
  );
  const periods: PeriodColumnMeta[] = Array.from({ length: periodCount }, (_, idx) => {
    const p = idx + 1;
    const masterSlot = masterSlotMap.get(p);
    const masterTime =
      masterSlot && masterSlot.startTime && masterSlot.endTime
        ? `${masterSlot.startTime} - ${masterSlot.endTime}`
        : '';
    return {
      period: p,
      timeRange: masterTime || inferredTimeMap.get(p) || DEFAULT_SLOT_TIMES[p] || '',
    };
  });

  const activeBreaks = masterBreaks.filter((b) => b.afterPeriod <= periodCount);
  const fridayOverrides = (masterSlots || [])
    .filter(
      (s) =>
        s.period <= periodCount &&
        s.fridayStartTime &&
        s.fridayEndTime &&
        (s.fridayStartTime !== s.startTime || s.fridayEndTime !== s.endTime)
    )
    .map((s) => `JP ${s.period} (${s.fridayStartTime}-${s.fridayEndTime})`);

  const fridayNote =
    fridayOverrides.length > 0
      ? `Khusus Jumat: ${fridayOverrides.slice(0, 6).join(', ')}${fridayOverrides.length > 6 ? ', ...' : ''}`
      : null;

  const breakParts = activeBreaks.map(
    (b) =>
      `${b.label} stlh JP ${b.afterPeriod} (${b.timeRange}${b.fridayTimeRange ? `; Jumat ${b.fridayTimeRange}` : ''})`
  );
  const noteSegments = [
    breakParts.length > 0 ? `Istirahat: ${breakParts.join(' · ')}` : '',
    fridayNote || '',
  ].filter(Boolean);
  const timetableNotesLine = noteSegments.length > 0 ? noteSegments.join('  |  ') : null;

  const hasSaturday =
    effectiveDayMode === '6-hari' || schedules.some((s) => s.day === 'Sabtu');
  const activeDays = hasSaturday ? MATRIX_DAYS_6 : MATRIX_DAYS_5;

  let totalJp = 0;

  const rows: DayMatrixRow[] = activeDays.map((day) => {
    const dayItems = parsedSchedules.filter((p) => p.schedule.day === day);
    const segmentsAtStart = new Map<number, MatrixSlotBlock[]>();
    const coveredByMultiAt = new Map<number, MatrixSlotBlock[]>();
    const dayPeriodSet = new Set<number>();

    dayItems.forEach(({ schedule, segments }) => {
      const palette = getSubjectAccentPalette(schedule.subject, subjectColorIndex);
      const subjectCode = getSubjectCode(schedule.subject);
      segments.forEach((seg) => {
        const clampedEnd = Math.min(periodCount, seg.end);
        const span = Math.max(1, clampedEnd - seg.start + 1);
        const block: MatrixSlotBlock = {
          schedule,
          startPeriod: seg.start,
          endPeriod: clampedEnd,
          span,
          palette,
          subjectCode,
        };
        const arr = segmentsAtStart.get(seg.start) || [];
        arr.push(block);
        segmentsAtStart.set(seg.start, arr);

        for (let p = seg.start; p <= clampedEnd; p++) {
          dayPeriodSet.add(p);
          const cov = coveredByMultiAt.get(p) || [];
          cov.push(block);
          coveredByMultiAt.set(p, cov);
        }
      });
    });

    totalJp += dayPeriodSet.size;

    const cells: MatrixGridCell[] = [];
    let p = 1;
    while (p <= periodCount) {
      const startingHere = segmentsAtStart.get(p) || [];
      if (startingHere.length === 0) {
        cells.push({ startPeriod: p, colSpan: 1, blocks: [] });
        p += 1;
        continue;
      }

      // Check if all blocks starting at p share the exact same span and no distinct schedules overlap inside [p+1..end]
      const firstSpan = startingHere[0].span;
      const allSameSpan = startingHere.every((b) => b.span === firstSpan);
      let canMerge = allSameSpan && firstSpan > 1;

      if (canMerge) {
        for (let checkP = p + 1; checkP <= p + firstSpan - 1; checkP++) {
          const otherStarts = segmentsAtStart.get(checkP) || [];
          if (otherStarts.length > 0) {
            canMerge = false;
            break;
          }
          const covered = coveredByMultiAt.get(checkP) || [];
          if (covered.length !== startingHere.length) {
            canMerge = false;
            break;
          }
        }
      }

      if (canMerge) {
        cells.push({
          startPeriod: p,
          colSpan: firstSpan,
          blocks: startingHere,
        });
        p += firstSpan;
      } else {
        // Fallback: render per-column cleanly so overlapping schedules stay visible
        const slotBlocks = coveredByMultiAt.get(p) || startingHere;
        cells.push({
          startPeriod: p,
          colSpan: 1,
          blocks: slotBlocks,
        });
        p += 1;
      }
    }

    return {
      day,
      shortCode: DAY_SHORT_CODE[day],
      cells,
      totalJp: dayPeriodSet.size,
    };
  });

  return {
    periods,
    rows,
    totalJp,
    totalSessions: schedules.length,
    uniqueClasses: Array.from(classSet).sort(compareClassNames),
    uniqueSubjects,
    uniqueTeachers: Array.from(teacherSet),
    subjectColorIndex,
    breaks: activeBreaks,
    fridayNote,
    timetableNotesLine,
  };
}
