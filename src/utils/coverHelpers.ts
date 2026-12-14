import jsPDF from 'jspdf';
import {
  AccountRole,
  CoverBlockTransform,
  CoverLayoutSettings,
  JournalEntry,
  PortalDatabase,
  SemesterType,
  Student,
  Teacher,
  TeachingSchedule,
} from '../types';
import {
  compareClassNames,
  fitContainDimensions,
  getAllTeacherClasses,
  getTeacherClassesForSubject,
  getTeacherSubjects,
  isNonTeachingSubjectLabel,
  normalizeCoverLayout,
  PngImageInfo,
} from './portalHelpers';

export interface CoverAssignmentRow {
  label: string;
  value: string;
}

export interface CoverDocumentData {
  schoolShortName: string;
  titleLines: string[];
  semesterDisplay: string;
  academicYearDisplay: string;
  teacherLabel: string;
  teacherName: string;
  assignmentRows: CoverAssignmentRow[];
  footerHeaderLines: string[];
  footerContactLines: string[];
}

export function compactCoverClassList(classes: string[]): string {
  const unique = Array.from(new Set(classes.map((c) => c.trim()).filter(Boolean))).sort(
    compareClassNames
  );
  if (unique.length === 0) return '';

  const parsed = unique.map((raw) => {
    const match = raw.match(/^(.*?)(\d+)$/);
    if (!match) {
      return { raw, prefix: null as string | null, num: null as number | null };
    }
    return { raw, prefix: match[1], num: Number(match[2]) };
  });

  const result: string[] = [];
  let i = 0;
  while (i < parsed.length) {
    const cur = parsed[i];
    if (cur.prefix === null || cur.num === null) {
      result.push(cur.raw);
      i += 1;
      continue;
    }

    let j = i;
    while (
      j + 1 < parsed.length &&
      parsed[j + 1].prefix === cur.prefix &&
      parsed[j + 1].num === (parsed[j].num as number) + 1
    ) {
      j += 1;
    }

    const runLen = j - i + 1;
    if (runLen >= 3) {
      result.push(`${cur.prefix}${cur.num}-${parsed[j].num}`);
      i = j + 1;
    } else {
      result.push(cur.raw);
      i += 1;
    }
  }

  return result.join(', ');
}

export function parseCoverExtraLines(rawText: string | undefined): CoverAssignmentRow[] {
  if (!rawText || !rawText.trim()) return [];
  return rawText
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => {
      const colonIdx = line.indexOf(':');
      if (colonIdx > 0) {
        return {
          label: line.slice(0, colonIdx).trim(),
          value: line.slice(colonIdx + 1).trim(),
        };
      }
      return {
        label: '',
        value: line,
      };
    });
}

export function buildCoverDocumentData(params: {
  db: PortalDatabase;
  reportAcademicYear: string;
  reportSemester: SemesterType;
  activeTeacher: Teacher | null;
  activeSignerName: string;
  activeRole?: AccountRole;
  selectedClasses: string[];
  selectedSubjects: string[];
  teachers: Teacher[];
  schedules: TeachingSchedule[];
  journals: JournalEntry[];
  students: Student[];
  coverTitle?: string;
  coverTeacherLabel?: string;
  coverSemesterStyle?: 'GASAL' | 'GANJIL';
  coverExtraLines?: string;
}): CoverDocumentData {
  const {
    db,
    reportAcademicYear,
    reportSemester,
    activeTeacher,
    activeSignerName,
    activeRole,
    selectedClasses,
    selectedSubjects,
    schedules,
    journals,
    students,
    coverTitle,
    coverTeacherLabel,
    coverSemesterStyle = 'GASAL',
    coverExtraLines,
  } = params;

  const { settings, session } = db;
  const kop = settings.kopSurat;

  const schoolShortName = (settings.schoolName || kop.line3 || 'SEKOLAH').trim().toUpperCase();

  const rawTitle = (
    coverTitle && coverTitle.trim()
      ? coverTitle
      : 'JURNAL PEMBELAJARAN\nPRESENSI DAFTAR NILAI\nSISWA'
  ).trim();
  const titleLines = rawTitle
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const semesterDisplay =
    reportSemester === 'Ganjil'
      ? coverSemesterStyle === 'GANJIL'
        ? 'Semester GANJIL'
        : 'Semester GASAL'
      : 'Semester GENAP';

  const academicYearDisplay = `Tahun Ajaran ${reportAcademicYear.replace('/', '–')}`;

  const defaultTeacherLabel =
    activeRole === 'Guru BK'
      ? 'Guru BK:'
      : activeRole === 'Wali Kelas' && !activeTeacher
      ? 'Wali Kelas:'
      : activeRole === 'Kepala Sekolah' && !activeTeacher
      ? 'Kepala Sekolah:'
      : 'Pengajar:';

  const teacherLabel =
    coverTeacherLabel && coverTeacherLabel.trim() ? coverTeacherLabel.trim() : defaultTeacherLabel;

  const teacherName = (
    activeTeacher?.name ||
    activeSignerName ||
    session.userName ||
    settings.teacherName ||
    'Guru Pengampu'
  ).trim();

  const selectedClassSet = new Set(selectedClasses.map((c) => c.trim()).filter(Boolean));
  const selectedSubjLowerSet = new Set(selectedSubjects.map((s) => s.trim().toLowerCase()).filter(Boolean));

  const assignmentRows: CoverAssignmentRow[] = [];
  const seenRowLabels = new Set<string>();

  const pushRow = (label: string, value: string) => {
    const cleanLabel = label.trim();
    const cleanValue = value.trim();
    if (!cleanLabel && !cleanValue) return;
    if (cleanLabel) {
      const key = cleanLabel.toLowerCase();
      if (seenRowLabels.has(key)) return;
      seenRowLabels.add(key);
    }
    assignmentRows.push({ label: cleanLabel, value: cleanValue });
  };

  if (activeTeacher) {
    const tNameLower = activeTeacher.name.trim().toLowerCase();
    const tSubjects = getTeacherSubjects(activeTeacher);
    const extraScheduleSubjects = schedules
      .filter((sc) => sc.teacherName.trim().toLowerCase() === tNameLower)
      .map((sc) => sc.subject.trim())
      .filter(Boolean);

    const allSubjList: string[] = [];
    const seenSubj = new Set<string>();
    [...tSubjects, ...extraScheduleSubjects].forEach((s) => {
      const lower = s.toLowerCase();
      if (!seenSubj.has(lower)) {
        seenSubj.add(lower);
        allSubjList.push(s);
      }
    });

    const filteredSubjList =
      selectedSubjLowerSet.size > 0
        ? allSubjList.filter((s) => selectedSubjLowerSet.has(s.toLowerCase()))
        : allSubjList;
    const effectiveSubjList = filteredSubjList.length > 0 ? filteredSubjList : allSubjList;

    effectiveSubjList.forEach((subj) => {
      const subjLower = subj.toLowerCase();
      const mapClasses = getTeacherClassesForSubject(activeTeacher, subj);
      const schedClasses = schedules
        .filter(
          (sc) =>
            sc.teacherName.trim().toLowerCase() === tNameLower &&
            sc.subject.trim().toLowerCase() === subjLower
        )
        .map((sc) => sc.className.trim())
        .filter(Boolean);
      const journalClasses =
        mapClasses.length === 0 && schedClasses.length === 0
          ? journals
              .filter((j) => j.subject.trim().toLowerCase() === subjLower)
              .map((j) => j.className.trim())
              .filter(Boolean)
          : [];

      const rawClasses = Array.from(new Set([...mapClasses, ...schedClasses, ...journalClasses])).sort(
        compareClassNames
      );
      const scopedClasses =
        selectedClassSet.size > 0 && rawClasses.some((c) => selectedClassSet.has(c))
          ? rawClasses.filter((c) => selectedClassSet.has(c))
          : rawClasses;

      if (scopedClasses.length > 0) {
        pushRow(subj, compactCoverClassList(scopedClasses));
      } else if (selectedClasses.length > 0 && getAllTeacherClasses(activeTeacher).length === 0) {
        pushRow(subj, compactCoverClassList(selectedClasses));
      } else if (!isNonTeachingSubjectLabel(subj)) {
        pushRow(subj, 'Semua Kelas Binaan');
      }
    });

    // Include homeroom / counseling classes automatically if applicable and not already shown
    const homeroomClasses = Array.from(
      new Set(
        students
          .filter((st) => st.homeroomTeacher.trim().toLowerCase() === tNameLower && st.className)
          .map((st) => st.className.trim())
      )
    ).sort(compareClassNames);
    if (homeroomClasses.length > 0 && !seenRowLabels.has('wali kelas')) {
      pushRow('Wali Kelas', compactCoverClassList(homeroomClasses));
    }

    const counselingClasses = Array.from(
      new Set(
        students
          .filter((st) => st.counselorTeacher.trim().toLowerCase() === tNameLower && st.className)
          .map((st) => st.className.trim())
      )
    ).sort(compareClassNames);
    if (counselingClasses.length > 0 && !seenRowLabels.has('bimbingan konseling')) {
      pushRow('Bimbingan Konseling', compactCoverClassList(counselingClasses));
    }
  } else {
    // Generic / Admin / Multi-teacher scope
    if (selectedSubjects.length > 0 && selectedSubjects.length <= 5) {
      const classSummary =
        selectedClasses.length > 0 ? compactCoverClassList(selectedClasses) : 'Semua Kelas';
      selectedSubjects.forEach((subj) => {
        pushRow(subj, classSummary);
      });
    } else {
      if (selectedSubjects.length > 0) {
        pushRow('Mata Pelajaran', selectedSubjects.join(', '));
      }
      if (selectedClasses.length > 0) {
        pushRow('Kelas', compactCoverClassList(selectedClasses));
      }
    }
  }

  // Merge user-defined extra lines (e.g. "Kokurikuler : X E 4", "TKA : Antropologi")
  parseCoverExtraLines(coverExtraLines).forEach((row) => {
    if (row.label) {
      const idx = assignmentRows.findIndex(
        (existing) => existing.label.toLowerCase() === row.label.toLowerCase()
      );
      if (idx >= 0) {
        assignmentRows[idx] = row;
      } else {
        assignmentRows.push(row);
      }
    } else {
      assignmentRows.push(row);
    }
  });

  const footerHeaderLines = [kop.line1, kop.line2, kop.line3 || settings.schoolName]
    .map((l) => (l || '').trim().toUpperCase())
    .filter(Boolean);

  const footerContactLines = [kop.line4, kop.line5, kop.line6]
    .map((l) => (l || '').trim())
    .filter(Boolean);

  return {
    schoolShortName,
    titleLines,
    semesterDisplay,
    academicYearDisplay,
    teacherLabel,
    teacherName,
    assignmentRows,
    footerHeaderLines,
    footerContactLines,
  };
}

export async function drawPdfCoverPage(params: {
  doc: jsPDF;
  cover: CoverDocumentData;
  leftLogoInfo: PngImageInfo | null;
  rightLogoInfo: PngImageInfo | null;
  coverLayout?: Partial<CoverLayoutSettings> | null;
}): Promise<void> {
  const { doc, cover, leftLogoInfo, rightLogoInfo } = params;
  const layout = normalizeCoverLayout(params.coverLayout);
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const isLandscape = pageW > pageH;

  const originX = 12;
  const originY = 12;
  const boxW = Math.max(80, pageW - 24);
  const boxH = Math.max(80, pageH - 24);

  const resolveBlockRect = (b: CoverBlockTransform) => {
    const xMm = originX + (b.x / 100) * boxW;
    const yMm = originY + (b.y / 100) * boxH;
    const wMm = b.widthPct
      ? Math.min(pageW - xMm - 4, (b.widthPct / 100) * boxW)
      : Math.max(20, originX + boxW - xMm);
    return { xMm, yMm, wMm: Math.max(20, wMm), scale: b.scale };
  };

  // Soft white background
  doc.setFillColor(255, 255, 255);
  doc.rect(0, 0, pageW, pageH, 'F');

  // 1. Bottom-left purple & gold decorative artwork (mapped 1:1 with SVG viewBox 0 0 260 220)
  {
    const wb = resolveBlockRect(layout.wave);
    const waveW = (isLandscape ? 41 : 48.5) * wb.scale;
    const waveH = waveW * (220 / 260);
    const wx = (sx: number) => wb.xMm + (sx / 260) * waveW;
    const wy = (sy: number) => wb.yMm + (sy / 220) * waveH;
    const k = wb.scale * (isLandscape ? 0.85 : 1);

    doc.setFillColor(109, 40, 217); // #6d28d9
    doc.path(
      [
        { op: 'm', c: [wx(0), wy(220)] },
        { op: 'l', c: [wx(0), wy(44)] },
        { op: 'c', c: [wx(92), wy(46), wx(154), wy(116), wx(148), wy(220)] },
        { op: 'h', c: [] },
      ],
      'F'
    );

    doc.setFillColor(91, 33, 182); // #5b21b6
    doc.path(
      [
        { op: 'm', c: [wx(0), wy(220)] },
        { op: 'l', c: [wx(0), wy(96)] },
        { op: 'c', c: [wx(66), wy(104), wx(114), wy(154), wx(118), wy(220)] },
        { op: 'h', c: [] },
      ],
      'F'
    );

    doc.setDrawColor(250, 204, 21); // #facc15
    doc.setLineWidth(Math.max(0.8, 1.6 * k));
    doc.path(
      [
        { op: 'm', c: [wx(0), wy(84)] },
        { op: 'c', c: [wx(82), wy(92), wx(142), wy(146), wx(155), wy(220)] },
      ],
      'S'
    );

    doc.setDrawColor(234, 179, 8); // #eab308
    doc.setLineWidth(Math.max(0.35, 0.55 * k));
    doc.setLineDashPattern([1.6 * k, 1.6 * k], 0);
    doc.path(
      [
        { op: 'm', c: [wx(0), wy(62)] },
        { op: 'c', c: [wx(104), wy(70), wx(174), wy(134), wx(182), wy(220)] },
      ],
      'S'
    );
    doc.setLineDashPattern([], 0);

    doc.setFillColor(109, 40, 217);
    doc.circle(wx(164), wy(146), (14 / 260) * waveW, 'F');
  }

  // 2. Bottom-right purple geometric lines (mapped 1:1 with SVG viewBox 0 0 240 90)
  {
    const lb = resolveBlockRect(layout.lines);
    const linesW = (isLandscape ? 42 : 48.5) * lb.scale;
    const linesH = linesW * (90 / 240);
    const lx = (sx: number) => lb.xMm + (sx / 240) * linesW;
    const ly = (sy: number) => lb.yMm + (sy / 90) * linesH;

    doc.setDrawColor(109, 40, 217);
    doc.setLineWidth(Math.max(0.3, 0.55 * lb.scale));
    doc.line(lx(16), ly(90), lx(78), ly(28));
    doc.line(lx(78), ly(28), lx(168), ly(28));
    doc.line(lx(92), ly(90), lx(148), ly(34));
    doc.line(lx(148), ly(34), lx(212), ly(34));
    doc.line(lx(168), ly(90), lx(226), ly(32));
  }

  // 3. Top-right School Logos + School Name
  {
    const hb = resolveBlockRect(layout.header);
    const rightEdge = hb.xMm + hb.wMm;
    const logoBoxMm = 15.3 * hb.scale;
    const logoGapMm = 2.6 * hb.scale;

    const logosToDraw: PngImageInfo[] = [];
    if (leftLogoInfo) logosToDraw.push(leftLogoInfo);
    if (rightLogoInfo) logosToDraw.push(rightLogoInfo);

    let textTopY = hb.yMm;
    if (logosToDraw.length > 0) {
      const fittedList = logosToDraw.map((info) => ({
        info,
        dim: fitContainDimensions(info.width, info.height, logoBoxMm, logoBoxMm),
      }));
      const totalW =
        fittedList.reduce((sum, item) => sum + item.dim.width, 0) +
        Math.max(0, fittedList.length - 1) * logoGapMm;
      let xCur = rightEdge - totalW;
      fittedList.forEach(({ info, dim }) => {
        const yPos = hb.yMm + (logoBoxMm - dim.height) / 2;
        doc.addImage(info.dataUrl, 'PNG', xCur, yPos, dim.width, dim.height);
        xCur += dim.width + logoGapMm;
      });
      textTopY = hb.yMm + logoBoxMm + 2.2 * hb.scale;
    }

    const nameSize = 12 * hb.scale;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(nameSize);
    doc.setTextColor(17, 24, 39);
    const nameLines = doc.splitTextToSize(cover.schoolShortName, hb.wMm) as string[];
    const step = nameSize * 0.352778 * 1.25;
    let ny = textTopY + nameSize * 0.352778 * 0.85;
    nameLines.forEach((nl) => {
      doc.text(nl, rightEdge, ny, { align: 'right' });
      ny += step;
    });
  }

  // 4. Title Block
  let titleBottomMm = 0;
  {
    const tb = resolveBlockRect(layout.title);
    const fontSize = (isLandscape ? 21 : 26) * tb.scale;
    const step = fontSize * 0.352778 * 1.14;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(fontSize);
    doc.setTextColor(17, 24, 39);
    let ty = tb.yMm + fontSize * 0.352778 * 0.85;
    cover.titleLines.forEach((line) => {
      const wrapped = doc.splitTextToSize(line, tb.wMm) as string[];
      wrapped.forEach((wLine) => {
        doc.text(wLine, tb.xMm, ty);
        ty += step;
      });
    });
    const lastBaseline = ty - step;
    titleBottomMm = lastBaseline + fontSize * 0.352778 * 0.35;
  }

  // 5. Semester & Academic Year Block
  let periodBottomMm = 0;
  {
    const pb = resolveBlockRect(layout.period);
    const fontSize = (isLandscape ? 12.5 : 14.5) * pb.scale;
    const step = fontSize * 0.352778 * 1.35;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(fontSize);
    doc.setTextColor(17, 24, 39);
    const safeTopMm = Math.max(pb.yMm, titleBottomMm + 4);
    let py = safeTopMm + fontSize * 0.352778 * 0.85;
    [cover.semesterDisplay, cover.academicYearDisplay].forEach((line) => {
      const wrapped = doc.splitTextToSize(line, pb.wMm) as string[];
      wrapped.forEach((wLine) => {
        doc.text(wLine, pb.xMm, py);
        py += step;
      });
    });
    const lastBaseline = py - step;
    periodBottomMm = lastBaseline + fontSize * 0.352778 * 0.35;
  }

  // 6. Teacher Block
  let teacherBottomMm = 0;
  {
    const trb = resolveBlockRect(layout.teacher);
    const lblSize = (isLandscape ? 12 : 13.5) * trb.scale;
    const nameSize = (isLandscape ? 16 : 19) * trb.scale;
    const safeTopMm = Math.max(trb.yMm, periodBottomMm + 4.5);
    let tryY = safeTopMm + lblSize * 0.352778 * 0.85;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(lblSize);
    doc.setTextColor(109, 40, 217); // #6d28d9
    doc.text(cover.teacherLabel, trb.xMm, tryY);
    tryY += lblSize * 0.352778 * 1.3 + nameSize * 0.352778 * 0.82;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(nameSize);
    doc.setTextColor(17, 24, 39);
    const nameStep = nameSize * 0.352778 * 1.25;
    const nameWrapped = doc.splitTextToSize(cover.teacherName, trb.wMm) as string[];
    nameWrapped.forEach((nLine) => {
      doc.text(nLine, trb.xMm, tryY);
      tryY += nameStep;
    });
    const lastBaseline = tryY - nameStep;
    teacherBottomMm = lastBaseline + nameSize * 0.352778 * 0.35;
  }

  // 7. Assignments List Block
  if (cover.assignmentRows.length > 0) {
    const ab = resolveBlockRect(layout.assignments);
    const denseMode = cover.assignmentRows.length > 5;
    const lblSize = (denseMode ? 10.5 : 12) * ab.scale;
    const valSize = (denseMode ? 9.5 : 11) * ab.scale;
    const safeTopMm = Math.max(ab.yMm, teacherBottomMm + 4);
    let ay = safeTopMm + lblSize * 0.352778 * 0.85;

    cover.assignmentRows.forEach((row) => {
      if (ay > pageH - 6) return;
      if (row.label) {
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(lblSize);
        doc.setTextColor(17, 24, 39);
        const lblWrapped = doc.splitTextToSize(`${row.label} :`, ab.wMm) as string[];
        lblWrapped.forEach((wLine) => {
          doc.text(wLine, ab.xMm, ay);
          ay += lblSize * 0.352778 * 1.28;
        });
      }
      if (row.value) {
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(valSize);
        doc.setTextColor(30, 41, 59);
        const valWrapped = doc.splitTextToSize(row.value, ab.wMm) as string[];
        valWrapped.forEach((vLine) => {
          if (ay <= pageH - 5) {
            doc.text(vLine, ab.xMm, ay);
            ay += valSize * 0.352778 * 1.3;
          }
        });
      }
      ay += (denseMode ? 1.4 : 2.3) * ab.scale;
    });
  }

  // 8. Bottom Institutional Footer Block
  {
    const fb = resolveBlockRect(layout.footer);
    const footerCenterX = fb.xMm + fb.wMm / 2;
    const hdrSize = 10 * fb.scale;
    const cntSize = 8 * fb.scale;
    let fy = fb.yMm + hdrSize * 0.352778 * 0.85;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(hdrSize);
    doc.setTextColor(17, 24, 39);
    cover.footerHeaderLines.forEach((line) => {
      const wrapped = doc.splitTextToSize(line, fb.wMm) as string[];
      wrapped.forEach((wLine) => {
        doc.text(wLine, footerCenterX, fy, { align: 'center' });
        fy += hdrSize * 0.352778 * 1.3;
      });
    });

    fy += 0.8 * fb.scale;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(cntSize);
    doc.setTextColor(30, 41, 59);
    cover.footerContactLines.forEach((line) => {
      const wrapped = doc.splitTextToSize(line, fb.wMm) as string[];
      wrapped.forEach((wLine) => {
        doc.text(wLine, footerCenterX, fy, { align: 'center' });
        fy += cntSize * 0.352778 * 1.32;
      });
    });
  }

  doc.setTextColor(0, 0, 0);
}

