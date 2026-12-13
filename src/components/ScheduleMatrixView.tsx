import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ClipboardPlus,
  FileDown,
  FileText,
  FileType2,
  ImageDown,
  Layers,
  Pencil,
  Printer,
  RotateCcw,
  Save,
  X,
} from 'lucide-react';
import {
  PaperSizeId,
  PortalDatabase,
  SignatureLayoutPreset,
  SignaturePositionSettings,
  SystemSettings,
  TeachingSchedule,
} from '../types';
import {
  compareClassNames,
  formatLongDateId,
  getPrintFontCss,
  getSignaturePresetCoords,
  getTodayISO,
  KOP_LINE_KEYS,
  normalizeKopLineSpacing,
  resolveKopLineStyle,
  sanitizeSignaturePositionSettings,
} from '../utils/portalHelpers';
import { resolveActiveSigner, resolvePrincipalStampImage } from '../utils/exportHelpers';
import {
  loadUserPrintPreferences,
  RoleCapabilities,
  saveUserPrintPreferences,
  UserRoleScope,
} from '../utils/rolePermissions';
import {
  buildScheduleMatrixModel,
  FORMAL_BW_PALETTE,
  getSubjectCode,
} from '../utils/scheduleMatrixHelpers';
import {
  exportAllTeachersMatrixToPdf,
  exportScheduleMatrixToPdf,
  exportScheduleMatrixToPng,
  exportScheduleMatrixToWordDoc,
  MatrixGroupMode,
  MatrixVisualTheme,
  printScheduleMatrixExact,
} from '../utils/scheduleMatrixExport';

type MatrixSigElementKey =
  | 'kepsek-sig'
  | 'guru-sig'
  | 'stamp'
  | 'kepsek-block'
  | 'guru-block';

type MatrixResizeHandleDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

type MatrixSigInteraction =
  | {
      kind: 'block';
      target: 'kepsek' | 'guru';
      startClientX: number;
      startClientY: number;
      initX: number;
      initY: number;
      canvasWidth: number;
    }
  | {
      kind: 'resize-block-width';
      target: 'kepsek' | 'guru';
      dir: 'e' | 'w';
      startClientX: number;
      startClientY: number;
      initWidth: number;
      initX: number;
      canvasWidth: number;
      alignCenter: boolean;
    }
  | {
      kind: 'move-kepsek-sig' | 'move-guru-sig' | 'move-stamp';
      startClientX: number;
      startClientY: number;
      initX: number;
      initY: number;
    }
  | {
      kind: 'resize-kepsek-sig' | 'resize-guru-sig' | 'resize-stamp';
      dir: MatrixResizeHandleDir;
      startClientX: number;
      startClientY: number;
      initHeight: number;
      initWidth: number;
      hasExplicitWidth: boolean;
      initOffsetX: number;
      initOffsetY: number;
      alignCenter: boolean;
    };

interface ScheduleMatrixViewProps {
  db: PortalDatabase;
  periodSchedules: TeachingSchedule[];
  filteredSchedules: TeachingSchedule[];
  roleScope: UserRoleScope;
  caps: RoleCapabilities;
  onEditSchedule?: (item: TeachingSchedule) => void;
  onCreateJournalFromSchedule?: (item: TeachingSchedule) => void;
  onUpdateSettings?: (updater: (prev: SystemSettings) => SystemSettings) => void;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
}

const PAPER_SIZES: PaperSizeId[] = ['A4', 'F4', 'Letter', 'Legal'];

function sanitizeFilenameSegment(raw: string): string {
  return (raw || 'Jadwal')
    .replace(/[^a-zA-Z0-9\u00C0-\u024F\s_-]/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .slice(0, 60);
}

export function ScheduleMatrixView({
  db,
  periodSchedules,
  filteredSchedules,
  roleScope,
  caps,
  onEditSchedule,
  onCreateJournalFromSchedule,
  onUpdateSettings,
  onToast,
}: ScheduleMatrixViewProps) {
  const { settings, session, teachers, accounts } = db;

  const defaultGroupMode: MatrixGroupMode =
    caps.isWaliKelas || caps.isGuruBk ? 'class' : 'teacher';

  const [groupMode, setGroupMode] = useState<MatrixGroupMode>(defaultGroupMode);
  const [selectedTeacher, setSelectedTeacher] = useState<string>('');
  const [selectedClass, setSelectedClass] = useState<string>('');
  const [visualTheme, setVisualTheme] = useState<MatrixVisualTheme>('modern');
  const [showKop, setShowKop] = useState<boolean>(false);
  const [showTimeSlots, setShowTimeSlots] = useState<boolean>(true);
  const [showSignature, setShowSignature] = useState<boolean>(false);
  const [paperSize, setPaperSize] = useState<PaperSizeId>('A4');
  const [exportingKind, setExportingKind] = useState<string | null>(null);
  const [selectedBlock, setSelectedBlock] = useState<TeachingSchedule | null>(null);

  const savedEffectiveSigPos = useMemo<SignaturePositionSettings>(() => {
    if (!caps.isAdmin) {
      const localPrefs = loadUserPrintPreferences(session.email);
      if (localPrefs?.signaturePosition) {
        return sanitizeSignaturePositionSettings(localPrefs.signaturePosition);
      }
    }
    return sanitizeSignaturePositionSettings(settings.signaturePosition);
  }, [caps.isAdmin, session.email, settings.signaturePosition]);

  const [sigPos, setSigPos] = useState<SignaturePositionSettings>(savedEffectiveSigPos);
  const [selectedMedia, setSelectedMedia] = useState<MatrixSigElementKey | null>(null);
  const [activeInteraction, setActiveInteraction] = useState<MatrixSigInteraction | null>(null);
  const sigCanvasRef = useRef<HTMLDivElement | null>(null);
  const prevSavedSigPosRef = useRef<string>(JSON.stringify(savedEffectiveSigPos));

  useEffect(() => {
    const nextStr = JSON.stringify(savedEffectiveSigPos);
    if (prevSavedSigPosRef.current !== nextStr) {
      setSigPos(savedEffectiveSigPos);
      prevSavedSigPosRef.current = nextStr;
    }
  }, [savedEffectiveSigPos]);

  const updateSigPos = (patch: Partial<SignaturePositionSettings>) => {
    setSigPos((prev) => sanitizeSignaturePositionSettings({ ...prev, ...patch }));
  };

  const hasUnsavedSigChanges = useMemo(
    () => JSON.stringify(sigPos) !== JSON.stringify(savedEffectiveSigPos),
    [sigPos, savedEffectiveSigPos]
  );

  const handleSaveSigPos = () => {
    const clean = sanitizeSignaturePositionSettings(sigPos);
    if (!caps.isAdmin) {
      const localPrefs = loadUserPrintPreferences(session.email);
      saveUserPrintPreferences(session.email, {
        ...settings.reportPrintPreferences,
        ...(localPrefs || {}),
        signaturePosition: clean,
      });
      prevSavedSigPosRef.current = JSON.stringify(clean);
      onToast('success', 'Posisi & ukuran tanda tangan pribadi berhasil disimpan.');
      return;
    }
    if (onUpdateSettings) {
      onUpdateSettings((prev) => ({
        ...prev,
        signaturePosition: clean,
      }));
      prevSavedSigPosRef.current = JSON.stringify(clean);
      onToast('success', 'Posisi & ukuran tanda tangan berhasil disimpan permanen.');
    }
  };

  const handleResetSigPos = () => {
    const base = {
      ...savedEffectiveSigPos,
      preset: 'kiri-kanan' as SignatureLayoutPreset,
      principalX: 8,
      principalY: 0,
      teacherX: 62,
      teacherY: 0,
      principalSignatureSize: 64,
      teacherSignatureSize: 64,
      stampSize: 78,
      principalSigOffsetX: 0,
      principalSigOffsetY: 0,
      teacherSigOffsetX: 0,
      teacherSigOffsetY: 0,
      stampOffsetX: -28,
      stampOffsetY: 0,
    };
    setSigPos(sanitizeSignaturePositionSettings(base));
    setSelectedMedia(null);
    onToast('info', 'Posisi dan ukuran tanda tangan dikembalikan ke pengaturan awal.');
  };

  const availableTeachers = useMemo(() => {
    const map = new Map<string, string>();
    periodSchedules.forEach((sc) => {
      const clean = sc.teacherName.trim();
      if (!clean) return;
      const lower = clean.toLowerCase();
      if (!map.has(lower)) map.set(lower, clean);
    });
    if (caps.isGuruMapel && map.size === 0) {
      const ownName = roleScope.matchedTeacher?.name || session.userName || settings.teacherName;
      if (ownName.trim()) map.set(ownName.trim().toLowerCase(), ownName.trim());
    }
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'id'));
  }, [periodSchedules, caps.isGuruMapel, roleScope.matchedTeacher?.name, session.userName, settings.teacherName]);

  const availableClasses = useMemo(() => {
    const set = new Set<string>();
    periodSchedules.forEach((sc) => {
      if (sc.className.trim()) set.add(sc.className.trim());
    });
    if (roleScope.allowedClasses) {
      roleScope.allowedClasses.forEach((c) => set.add(c));
    }
    return Array.from(set).sort(compareClassNames);
  }, [periodSchedules, roleScope.allowedClasses]);

  useEffect(() => {
    if (groupMode === 'teacher') {
      if (!selectedTeacher || !availableTeachers.includes(selectedTeacher)) {
        const ownCandidate =
          availableTeachers.find(
            (t) =>
              t.toLowerCase() ===
              (roleScope.matchedTeacher?.name || session.userName || '').trim().toLowerCase()
          ) || availableTeachers[0] || '';
        setSelectedTeacher(ownCandidate);
      }
    } else if (groupMode === 'class') {
      if (!selectedClass || !availableClasses.includes(selectedClass)) {
        setSelectedClass(availableClasses[0] || '');
      }
    }
  }, [
    groupMode,
    availableTeachers,
    availableClasses,
    selectedTeacher,
    selectedClass,
    roleScope.matchedTeacher?.name,
    session.userName,
  ]);

  const matrixSchedules = useMemo(() => {
    if (groupMode === 'teacher') {
      if (!selectedTeacher) return periodSchedules;
      return periodSchedules.filter(
        (s) => s.teacherName.trim().toLowerCase() === selectedTeacher.trim().toLowerCase()
      );
    }
    if (groupMode === 'class') {
      if (!selectedClass) return periodSchedules;
      return periodSchedules.filter((s) => s.className.trim() === selectedClass.trim());
    }
    return filteredSchedules;
  }, [groupMode, selectedTeacher, selectedClass, periodSchedules, filteredSchedules]);

  const matrixModel = useMemo(
    () =>
      buildScheduleMatrixModel({
        schedules: matrixSchedules,
        effectiveDayMode: settings.effectiveDayMode,
        minPeriodCount: 10,
        lessonPeriodSlots: settings.lessonPeriodSlots,
        lessonBreakSlots: settings.lessonBreakSlots,
      }),
    [
      matrixSchedules,
      settings.effectiveDayMode,
      settings.lessonPeriodSlots,
      settings.lessonBreakSlots,
    ]
  );

  const matchedTeacherMeta = useMemo(() => {
    if (groupMode !== 'teacher' || !selectedTeacher) return null;
    const lower = selectedTeacher.trim().toLowerCase();
    const teacherObj =
      teachers.find((t) => t.name.trim().toLowerCase() === lower) ??
      roleScope.matchedTeacher;
    const accountObj = accounts.find((a) => a.name.trim().toLowerCase() === lower) ?? null;
    return {
      nip: teacherObj?.nip || accountObj?.nip || '',
      accountId: accountObj?.id,
    };
  }, [groupMode, selectedTeacher, teachers, accounts, roleScope.matchedTeacher]);

  const targetTitle = useMemo(() => {
    if (groupMode === 'teacher') {
      return selectedTeacher || roleScope.matchedTeacher?.name || session.userName || 'Jadwal Guru';
    }
    if (groupMode === 'class') {
      return selectedClass ? `Jadwal Kelas ${selectedClass}` : 'Jadwal Kelas';
    }
    return 'Matriks Jadwal Mengajar';
  }, [groupMode, selectedTeacher, selectedClass, roleScope.matchedTeacher?.name, session.userName]);

  const targetSubtitle = useMemo(() => {
    if (groupMode === 'teacher') {
      return matrixModel.uniqueSubjects.length > 0
        ? `Mata Pelajaran: ${matrixModel.uniqueSubjects.join(', ')}`
        : 'Jadwal Mengajar Mingguan';
    }
    if (groupMode === 'class') {
      return `${matrixModel.uniqueSubjects.length} Mata Pelajaran · ${matrixModel.uniqueTeachers.length} Guru Pengampu`;
    }
    return `${matrixModel.uniqueClasses.length} Kelas · ${matrixModel.uniqueSubjects.length} Mata Pelajaran`;
  }, [groupMode, matrixModel]);

  const filenameBase = useMemo(() => {
    const prefix =
      groupMode === 'teacher'
        ? `Jadwal_${sanitizeFilenameSegment(targetTitle)}`
        : groupMode === 'class'
        ? `Jadwal_Kelas_${sanitizeFilenameSegment(selectedClass || 'Semua')}`
        : 'Matriks_Jadwal_Mengajar';
    return `${prefix}_${getTodayISO()}`;
  }, [groupMode, targetTitle, selectedClass]);

  const buildExportPayload = () => ({
    db,
    schedules: matrixSchedules,
    groupMode,
    targetTitle,
    targetSubtitle,
    teacherNip: matchedTeacherMeta?.nip || '',
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    paperSize,
    filenameBase,
    overrideAccountId: matchedTeacherMeta?.accountId,
    signaturePosition: sigPos,
  });

  const runExport = async (kind: string, fn: () => Promise<void>, successMsg: string) => {
    if (matrixSchedules.length === 0) {
      onToast('error', 'Belum ada jadwal mengajar pada pilihan ini untuk diekspor.');
      return;
    }
    setExportingKind(kind);
    try {
      await fn();
      onToast('success', successMsg);
    } catch {
      onToast('error', 'Gagal menyiapkan file matriks jadwal. Coba kembali.');
    } finally {
      setExportingKind(null);
    }
  };

  const isFormal = visualTheme === 'formal';
  const activeSigner = useMemo(
    () => resolveActiveSigner(db, matchedTeacherMeta?.accountId),
    [db, matchedTeacherMeta?.accountId]
  );
  const stampImage = useMemo(() => resolvePrincipalStampImage(db), [db]);
  const showSignatureImage = settings.reportPrintPreferences?.showSignatureImage ?? true;

  useEffect(() => {
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setSelectedMedia(null);
      }
    };
    window.addEventListener('keydown', handleEsc);
    return () => window.removeEventListener('keydown', handleEsc);
  }, []);

  const measureLiveSigCoords = (el: HTMLElement) => {
    const canvas = el.closest('[data-sig-canvas="true"]') as HTMLElement | null;
    const canvasRect = canvas?.getBoundingClientRect() || sigCanvasRef.current?.getBoundingClientRect();
    const canvasWidth = Math.max(canvasRect?.width || 800, 1);

    if (sigPos.preset === 'bebas') {
      return {
        canvasWidth,
        principalX: sigPos.principalX,
        principalY: sigPos.principalY,
        teacherX: sigPos.teacherX,
        teacherY: sigPos.teacherY,
        switched: false,
      };
    }

    const fallback = getSignaturePresetCoords(sigPos.preset, sigPos);
    if (!canvas || !canvasRect) {
      return { canvasWidth, ...fallback, switched: true };
    }

    const kBlock = canvas.querySelector('[data-sig-block="kepsek"]') as HTMLElement | null;
    const gBlock = canvas.querySelector('[data-sig-block="guru"]') as HTMLElement | null;

    const kX = kBlock
      ? Math.max(0, Math.min(88, Math.round(((kBlock.getBoundingClientRect().left - canvasRect.left) / canvasWidth) * 100)))
      : fallback.principalX;
    const kY = kBlock
      ? Math.max(0, Math.min(320, Math.round(kBlock.getBoundingClientRect().top - canvasRect.top)))
      : fallback.principalY;
    const gX = gBlock
      ? Math.max(0, Math.min(88, Math.round(((gBlock.getBoundingClientRect().left - canvasRect.left) / canvasWidth) * 100)))
      : fallback.teacherX;
    const gY = gBlock
      ? Math.max(0, Math.min(320, Math.round(gBlock.getBoundingClientRect().top - canvasRect.top)))
      : fallback.teacherY;

    return {
      canvasWidth,
      principalX: kX,
      principalY: kY,
      teacherX: gX,
      teacherY: gY,
      switched: true,
    };
  };

  const handleSigPointerDown = (
    target: 'kepsek' | 'guru',
    e: React.PointerEvent<HTMLDivElement>
  ) => {
    e.stopPropagation();
    setSelectedMedia(target === 'kepsek' ? 'kepsek-block' : 'guru-block');
    const coords = measureLiveSigCoords(e.currentTarget);

    if (coords.switched) {
      updateSigPos({
        preset: 'bebas',
        principalX: coords.principalX,
        principalY: coords.principalY,
        teacherX: coords.teacherX,
        teacherY: coords.teacherY,
      });
    }

    setActiveInteraction({
      kind: 'block',
      target,
      startClientX: e.clientX,
      startClientY: e.clientY,
      initX: target === 'kepsek' ? coords.principalX : coords.teacherX,
      initY: target === 'kepsek' ? coords.principalY : coords.teacherY,
      canvasWidth: coords.canvasWidth,
    });
  };

  const startBlockWidthResize = (
    target: 'kepsek' | 'guru',
    dir: 'e' | 'w',
    e: React.PointerEvent<HTMLElement>
  ) => {
    e.preventDefault();
    e.stopPropagation();
    setSelectedMedia(target === 'kepsek' ? 'kepsek-block' : 'guru-block');
    const coords = measureLiveSigCoords(e.currentTarget);
    const curW =
      target === 'kepsek'
        ? Math.max(150, Math.min(420, sigPos.principalBlockWidth ?? 220))
        : Math.max(150, Math.min(420, sigPos.teacherBlockWidth ?? 220));
    if (dir === 'w' && coords.switched) {
      updateSigPos({
        preset: 'bebas',
        principalX: coords.principalX,
        principalY: coords.principalY,
        teacherX: coords.teacherX,
        teacherY: coords.teacherY,
      });
    }
    setActiveInteraction({
      kind: 'resize-block-width',
      target,
      dir,
      startClientX: e.clientX,
      startClientY: e.clientY,
      initWidth: curW,
      initX: target === 'kepsek' ? coords.principalX : coords.teacherX,
      canvasWidth: coords.canvasWidth,
      alignCenter: sigPos.preset === 'tengah',
    });
  };

  const startMediaInteraction = (
    kind:
      | 'move-kepsek-sig'
      | 'move-guru-sig'
      | 'move-stamp'
      | 'resize-kepsek-sig'
      | 'resize-guru-sig'
      | 'resize-stamp',
    mediaKey: 'kepsek-sig' | 'guru-sig' | 'stamp',
    e: React.PointerEvent<HTMLElement>,
    dir: MatrixResizeHandleDir = 'se'
  ) => {
    e.preventDefault();
    e.stopPropagation();
    setSelectedMedia(mediaKey);

    if (kind === 'move-kepsek-sig') {
      setActiveInteraction({
        kind,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initX: sigPos.principalSigOffsetX ?? 0,
        initY: sigPos.principalSigOffsetY ?? 0,
      });
    } else if (kind === 'move-guru-sig') {
      setActiveInteraction({
        kind,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initX: sigPos.teacherSigOffsetX ?? 0,
        initY: sigPos.teacherSigOffsetY ?? 0,
      });
    } else if (kind === 'move-stamp') {
      setActiveInteraction({
        kind,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initX: sigPos.stampOffsetX ?? 0,
        initY: sigPos.stampOffsetY ?? 0,
      });
    } else if (kind === 'resize-kepsek-sig') {
      const boxRect = e.currentTarget.closest('[data-sig-media-item="true"]')?.getBoundingClientRect();
      const curH = sigPos.principalSignatureSize ?? sigPos.signatureSize ?? 60;
      const explicitW = sigPos.principalSignatureWidth;
      setActiveInteraction({
        kind,
        dir,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initHeight: curH,
        initWidth: explicitW && explicitW > 0 ? explicitW : Math.max(20, Math.round(boxRect?.width || curH * 1.6)),
        hasExplicitWidth: Boolean(explicitW && explicitW > 0),
        initOffsetX: sigPos.principalSigOffsetX ?? 0,
        initOffsetY: sigPos.principalSigOffsetY ?? 0,
        alignCenter: sigPos.preset === 'tengah',
      });
    } else if (kind === 'resize-guru-sig') {
      const boxRect = e.currentTarget.closest('[data-sig-media-item="true"]')?.getBoundingClientRect();
      const curH = sigPos.teacherSignatureSize ?? sigPos.signatureSize ?? 60;
      const explicitW = sigPos.teacherSignatureWidth;
      setActiveInteraction({
        kind,
        dir,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initHeight: curH,
        initWidth: explicitW && explicitW > 0 ? explicitW : Math.max(20, Math.round(boxRect?.width || curH * 1.6)),
        hasExplicitWidth: Boolean(explicitW && explicitW > 0),
        initOffsetX: sigPos.teacherSigOffsetX ?? 0,
        initOffsetY: sigPos.teacherSigOffsetY ?? 0,
        alignCenter: sigPos.preset === 'tengah',
      });
    } else {
      const curH = sigPos.stampSize ?? 70;
      const explicitW = sigPos.stampWidth;
      setActiveInteraction({
        kind: 'resize-stamp',
        dir,
        startClientX: e.clientX,
        startClientY: e.clientY,
        initHeight: curH,
        initWidth: explicitW && explicitW > 0 ? explicitW : curH,
        hasExplicitWidth: Boolean(explicitW && explicitW > 0 && explicitW !== curH),
        initOffsetX: sigPos.stampOffsetX ?? 0,
        initOffsetY: sigPos.stampOffsetY ?? 0,
        alignCenter: sigPos.preset === 'tengah',
      });
    }
  };

  useEffect(() => {
    if (!activeInteraction) return;

    const handleWindowPointerMove = (e: PointerEvent) => {
      const dx = e.clientX - activeInteraction.startClientX;
      const dy = e.clientY - activeInteraction.startClientY;

      if (activeInteraction.kind === 'block') {
        const dxPct = (dx / Math.max(activeInteraction.canvasWidth, 1)) * 100;
        const nextX = Math.max(0, Math.min(88, Math.round(activeInteraction.initX + dxPct)));
        const nextY = Math.max(0, Math.min(320, Math.round(activeInteraction.initY + dy)));
        if (activeInteraction.target === 'kepsek') {
          updateSigPos({ preset: 'bebas', principalX: nextX, principalY: nextY });
        } else {
          updateSigPos({ preset: 'bebas', teacherX: nextX, teacherY: nextY });
        }
      } else if (activeInteraction.kind === 'resize-block-width') {
        const sx = activeInteraction.dir === 'e' ? 1 : -1;
        const nextWidth = Math.max(150, Math.min(420, Math.round(activeInteraction.initWidth + sx * dx)));
        const deltaW = nextWidth - activeInteraction.initWidth;
        if (activeInteraction.target === 'kepsek') {
          if (activeInteraction.dir === 'w') {
            const dxPct = (-deltaW / Math.max(activeInteraction.canvasWidth, 1)) * 100;
            updateSigPos({
              preset: 'bebas',
              principalBlockWidth: nextWidth,
              principalX: Math.max(0, Math.min(88, Math.round(activeInteraction.initX + dxPct))),
            });
          } else {
            updateSigPos({ principalBlockWidth: nextWidth });
          }
        } else {
          if (activeInteraction.dir === 'w') {
            const dxPct = (-deltaW / Math.max(activeInteraction.canvasWidth, 1)) * 100;
            updateSigPos({
              preset: 'bebas',
              teacherBlockWidth: nextWidth,
              teacherX: Math.max(0, Math.min(88, Math.round(activeInteraction.initX + dxPct))),
            });
          } else {
            updateSigPos({ teacherBlockWidth: nextWidth });
          }
        }
      } else if (activeInteraction.kind === 'move-kepsek-sig') {
        updateSigPos({
          principalSigOffsetX: Math.max(-600, Math.min(600, Math.round(activeInteraction.initX + dx))),
          principalSigOffsetY: Math.max(-240, Math.min(240, Math.round(activeInteraction.initY + dy))),
        });
      } else if (activeInteraction.kind === 'move-guru-sig') {
        updateSigPos({
          teacherSigOffsetX: Math.max(-600, Math.min(600, Math.round(activeInteraction.initX + dx))),
          teacherSigOffsetY: Math.max(-240, Math.min(240, Math.round(activeInteraction.initY + dy))),
        });
      } else if (activeInteraction.kind === 'move-stamp') {
        updateSigPos({
          stampOffsetX: Math.max(-600, Math.min(600, Math.round(activeInteraction.initX + dx))),
          stampOffsetY: Math.max(-240, Math.min(240, Math.round(activeInteraction.initY + dy))),
        });
      } else if (
        activeInteraction.kind === 'resize-kepsek-sig' ||
        activeInteraction.kind === 'resize-guru-sig'
      ) {
        const {
          dir,
          initHeight,
          initWidth,
          hasExplicitWidth,
          initOffsetX,
          initOffsetY,
          alignCenter,
        } = activeInteraction;
        const isKepsek = activeInteraction.kind === 'resize-kepsek-sig';
        const isCorner = dir === 'nw' || dir === 'ne' || dir === 'sw' || dir === 'se';
        let nextH = initHeight;
        let nextW = initWidth;
        let explicitWidth: number | undefined = hasExplicitWidth ? initWidth : undefined;
        let nextOffX = initOffsetX;
        let nextOffY = initOffsetY;

        if (isCorner) {
          const sx = dir.includes('e') ? 1 : -1;
          const sy = dir.includes('s') ? 1 : -1;
          const ratioDelta =
            ((sx * dx) / Math.max(initWidth, 20) + (sy * dy) / Math.max(initHeight, 16)) / 2;
          const minScale = Math.max(16 / initHeight, 20 / initWidth);
          const maxScale = Math.min(320 / initHeight, 480 / initWidth);
          const clampedScale = Math.max(minScale, Math.min(maxScale, 1 + ratioDelta));
          nextH = Math.max(16, Math.min(320, Math.round(initHeight * clampedScale)));
          nextW = Math.max(20, Math.min(480, Math.round(initWidth * clampedScale)));
          explicitWidth = hasExplicitWidth ? nextW : undefined;
          const deltaW = nextW - initWidth;
          const deltaH = nextH - initHeight;
          if (alignCenter) {
            nextOffX = Math.round(initOffsetX + (sx > 0 ? deltaW / 2 : -deltaW / 2));
          } else if (sx < 0) {
            nextOffX = Math.round(initOffsetX - deltaW);
          }
          nextOffY = Math.round(initOffsetY + (sy > 0 ? deltaH / 2 : -deltaH / 2));
        } else if (dir === 'e' || dir === 'w') {
          const sx = dir === 'e' ? 1 : -1;
          nextW = Math.max(20, Math.min(480, Math.round(initWidth + sx * dx)));
          explicitWidth = nextW;
          const deltaW = nextW - initWidth;
          if (alignCenter) {
            nextOffX = Math.round(initOffsetX + (sx > 0 ? deltaW / 2 : -deltaW / 2));
          } else if (sx < 0) {
            nextOffX = Math.round(initOffsetX - deltaW);
          }
        } else {
          const sy = dir === 's' ? 1 : -1;
          nextH = Math.max(16, Math.min(320, Math.round(initHeight + sy * dy)));
          explicitWidth = initWidth;
          const deltaH = nextH - initHeight;
          nextOffY = Math.round(initOffsetY + (sy > 0 ? deltaH / 2 : -deltaH / 2));
        }

        const clampedOffX = Math.max(-600, Math.min(600, nextOffX));
        const clampedOffY = Math.max(-240, Math.min(240, nextOffY));
        if (isKepsek) {
          updateSigPos({
            principalSignatureSize: nextH,
            principalSignatureWidth: explicitWidth,
            principalSigOffsetX: clampedOffX,
            principalSigOffsetY: clampedOffY,
          });
        } else {
          updateSigPos({
            teacherSignatureSize: nextH,
            teacherSignatureWidth: explicitWidth,
            teacherSigOffsetX: clampedOffX,
            teacherSigOffsetY: clampedOffY,
          });
        }
      } else if (activeInteraction.kind === 'resize-stamp') {
        const { dir, initHeight, initWidth, hasExplicitWidth, initOffsetX, initOffsetY } =
          activeInteraction;
        const isCorner = dir === 'nw' || dir === 'ne' || dir === 'sw' || dir === 'se';
        let nextH = initHeight;
        let nextW = initWidth;
        let explicitStampWidth: number | undefined = hasExplicitWidth ? initWidth : undefined;
        let nextOffX = initOffsetX;
        let nextOffY = initOffsetY;

        if (isCorner) {
          const sx = dir.includes('e') ? 1 : -1;
          const sy = dir.includes('s') ? 1 : -1;
          const ratioDelta =
            ((sx * dx) / Math.max(initWidth, 20) + (sy * dy) / Math.max(initHeight, 20)) / 2;
          const minScale = Math.max(20 / initHeight, 20 / initWidth);
          const maxScale = Math.min(320 / initHeight, 360 / initWidth);
          const clampedScale = Math.max(minScale, Math.min(maxScale, 1 + ratioDelta));
          nextH = Math.max(20, Math.min(320, Math.round(initHeight * clampedScale)));
          nextW = Math.max(20, Math.min(360, Math.round(initWidth * clampedScale)));
          explicitStampWidth = hasExplicitWidth || nextW !== nextH ? nextW : undefined;
          const deltaW = nextW - initWidth;
          const deltaH = nextH - initHeight;
          nextOffX = Math.round(initOffsetX + (sx > 0 ? deltaW / 2 : -deltaW / 2));
          nextOffY = Math.round(initOffsetY + (sy > 0 ? deltaH / 2 : -deltaH / 2));
        } else if (dir === 'e' || dir === 'w') {
          const sx = dir === 'e' ? 1 : -1;
          nextW = Math.max(20, Math.min(360, Math.round(initWidth + sx * dx)));
          explicitStampWidth = nextW !== nextH ? nextW : undefined;
          const deltaW = nextW - initWidth;
          nextOffX = Math.round(initOffsetX + (sx > 0 ? deltaW / 2 : -deltaW / 2));
        } else {
          const sy = dir === 's' ? 1 : -1;
          nextH = Math.max(20, Math.min(320, Math.round(initHeight + sy * dy)));
          explicitStampWidth = initWidth !== nextH ? initWidth : undefined;
          const deltaH = nextH - initHeight;
          nextOffY = Math.round(initOffsetY + (sy > 0 ? deltaH / 2 : -deltaH / 2));
        }

        updateSigPos({
          stampSize: nextH,
          stampWidth: explicitStampWidth,
          stampOffsetX: Math.max(-600, Math.min(600, nextOffX)),
          stampOffsetY: Math.max(-240, Math.min(240, nextOffY)),
        });
      }
    };

    const handleWindowPointerUp = () => {
      setActiveInteraction(null);
    };

    window.addEventListener('pointermove', handleWindowPointerMove);
    window.addEventListener('pointerup', handleWindowPointerUp);
    window.addEventListener('pointercancel', handleWindowPointerUp);
    return () => {
      window.removeEventListener('pointermove', handleWindowPointerMove);
      window.removeEventListener('pointerup', handleWindowPointerUp);
      window.removeEventListener('pointercancel', handleWindowPointerUp);
    };
  }, [activeInteraction]);

  const renderTransformHandles = (
    resizeKind: 'resize-kepsek-sig' | 'resize-guru-sig' | 'resize-stamp',
    mediaKey: 'kepsek-sig' | 'guru-sig' | 'stamp',
    accent: 'indigo' | 'emerald',
    isSelected: boolean,
    hoverVisibilityClass: string
  ) => {
    const borderColor = accent === 'emerald' ? 'border-emerald-600' : 'border-indigo-600';
    const visClass = isSelected ? 'opacity-100' : `opacity-0 ${hoverVisibilityClass}`;
    const cornerSpecs: { dir: MatrixResizeHandleDir; posClass: string; cursorClass: string; label: string }[] = [
      { dir: 'nw', posClass: '-top-2 -left-2', cursorClass: 'cursor-nwse-resize', label: 'Tarik sudut kiri atas' },
      { dir: 'ne', posClass: '-top-2 -right-2', cursorClass: 'cursor-nesw-resize', label: 'Tarik sudut kanan atas' },
      { dir: 'sw', posClass: '-bottom-2 -left-2', cursorClass: 'cursor-nesw-resize', label: 'Tarik sudut kiri bawah' },
      { dir: 'se', posClass: '-bottom-2 -right-2', cursorClass: 'cursor-nwse-resize', label: 'Tarik sudut kanan bawah' },
    ];
    const edgeSpecs: { dir: MatrixResizeHandleDir; posClass: string; barClass: string; cursorClass: string; label: string }[] = [
      { dir: 'n', posClass: '-top-2 left-1/2 -translate-x-1/2 w-6 h-4', barClass: 'w-4 h-1.5', cursorClass: 'cursor-ns-resize', label: 'Tarik tinggi ke atas' },
      { dir: 's', posClass: '-bottom-2 left-1/2 -translate-x-1/2 w-6 h-4', barClass: 'w-4 h-1.5', cursorClass: 'cursor-ns-resize', label: 'Tarik tinggi ke bawah' },
      { dir: 'w', posClass: '-left-2 top-1/2 -translate-y-1/2 w-4 h-6', barClass: 'w-1.5 h-4', cursorClass: 'cursor-ew-resize', label: 'Tarik lebar ke kiri' },
      { dir: 'e', posClass: '-right-2 top-1/2 -translate-y-1/2 w-4 h-6', barClass: 'w-1.5 h-4', cursorClass: 'cursor-ew-resize', label: 'Tarik lebar ke kanan' },
    ];

    return (
      <>
        {cornerSpecs.map((c) => (
          <button
            key={c.dir}
            type="button"
            onPointerDown={(e) => startMediaInteraction(resizeKind, mediaKey, e, c.dir)}
            onClick={(e) => e.stopPropagation()}
            title={`${c.label} untuk memperbesar / memperkecil secara proporsional`}
            style={{ touchAction: 'none' }}
            className={`absolute ${c.posClass} w-4 h-4 flex items-center justify-center ${c.cursorClass} z-30 transition-opacity ${visClass}`}
            aria-label={c.label}
          >
            <span className={`w-2.5 h-2.5 rounded-[2px] bg-white border-2 ${borderColor} shadow-xs block`} />
          </button>
        ))}
        {edgeSpecs.map((ed) => (
          <button
            key={ed.dir}
            type="button"
            onPointerDown={(e) => startMediaInteraction(resizeKind, mediaKey, e, ed.dir)}
            onClick={(e) => e.stopPropagation()}
            title={`${ed.label} untuk menarik ukuran secara bebas`}
            style={{ touchAction: 'none' }}
            className={`absolute ${ed.posClass} flex items-center justify-center ${ed.cursorClass} z-30 transition-opacity ${visClass}`}
            aria-label={ed.label}
          >
            <span className={`${ed.barClass} rounded-full bg-white border ${borderColor} shadow-xs block`} />
          </button>
        ))}
      </>
    );
  };

  const kepsekSigSizePx = Math.max(16, Math.min(320, sigPos.principalSignatureSize ?? sigPos.signatureSize ?? 60));
  const guruSigSizePx = Math.max(16, Math.min(320, sigPos.teacherSignatureSize ?? sigPos.signatureSize ?? 60));
  const kepsekSigWidthPx =
    sigPos.principalSignatureWidth && sigPos.principalSignatureWidth > 0
      ? Math.max(20, Math.min(480, sigPos.principalSignatureWidth))
      : undefined;
  const guruSigWidthPx =
    sigPos.teacherSignatureWidth && sigPos.teacherSignatureWidth > 0
      ? Math.max(20, Math.min(480, sigPos.teacherSignatureWidth))
      : undefined;
  const stampSizePx = Math.max(20, Math.min(320, sigPos.stampSize ?? 70));
  const stampWidthPx =
    sigPos.stampWidth && sigPos.stampWidth > 0
      ? Math.max(20, Math.min(360, sigPos.stampWidth))
      : stampSizePx;
  const kepsekBlockWidthPx = Math.max(150, Math.min(420, sigPos.principalBlockWidth ?? 220));
  const guruBlockWidthPx = Math.max(150, Math.min(420, sigPos.teacherBlockWidth ?? 220));
  const kepsekSigOffsetX = sigPos.principalSigOffsetX ?? 0;
  const kepsekSigOffsetY = sigPos.principalSigOffsetY ?? 0;
  const guruSigOffsetX = sigPos.teacherSigOffsetX ?? 0;
  const guruSigOffsetY = sigPos.teacherSigOffsetY ?? 0;
  const stampOffsetX = sigPos.stampOffsetX ?? 0;
  const stampOffsetY = sigPos.stampOffsetY ?? 0;
  const stampOnKepsek = Boolean(sigPos.showStamp && (sigPos.stampTarget || 'kepsek') === 'kepsek');
  const stampOnGuru = Boolean(sigPos.showStamp && sigPos.stampTarget === 'guru');

  return (
    <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
      {/* Control & Download Bar */}
      <div className="px-4 sm:px-5 py-4 border-b border-slate-200 space-y-3.5">
        <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900">
              Matriks Jadwal Mingguan (Format Grid Visual)
            </h2>
            <p className="text-xs text-slate-500">
              Pratinjau jadwal per hari &amp; jam pelajaran siap unduh PNG HD, PDF, Word, atau cetak langsung
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Group Mode Switch */}
            <div
              className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-100 p-0.5 text-xs"
              role="group"
              aria-label="Pengelompokan matriks jadwal"
            >
              <button
                type="button"
                onClick={() => setGroupMode('teacher')}
                className={`min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  groupMode === 'teacher'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Per Guru
              </button>
              <button
                type="button"
                onClick={() => setGroupMode('class')}
                className={`min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  groupMode === 'class'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Per Kelas
              </button>
              <button
                type="button"
                onClick={() => setGroupMode('all')}
                className={`min-h-[38px] sm:min-h-0 px-3 py-1.5 rounded-md font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  groupMode === 'all'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Sesuai Filter
              </button>
            </div>

            {groupMode === 'teacher' && (
              <select
                value={selectedTeacher}
                onChange={(e) => setSelectedTeacher(e.target.value)}
                disabled={availableTeachers.length <= 1}
                aria-label="Pilih guru untuk matriks jadwal"
                className="compact-select min-h-[42px] sm:min-h-0 px-3 py-1.5 text-xs sm:text-sm font-semibold border border-slate-200 rounded-lg bg-white text-slate-800 focus:outline-none focus:border-indigo-600 disabled:bg-slate-50"
              >
                {availableTeachers.length === 0 ? (
                  <option value="">Belum ada jadwal guru</option>
                ) : (
                  availableTeachers.map((t) => (
                    <option key={t} value={t}>
                      {t}
                    </option>
                  ))
                )}
              </select>
            )}

            {groupMode === 'class' && (
              <select
                value={selectedClass}
                onChange={(e) => setSelectedClass(e.target.value)}
                aria-label="Pilih kelas untuk matriks jadwal"
                className="compact-select min-h-[42px] sm:min-h-0 px-3 py-1.5 text-xs sm:text-sm font-semibold border border-slate-200 rounded-lg bg-white text-slate-800 focus:outline-none focus:border-indigo-600"
              >
                {availableClasses.length === 0 ? (
                  <option value="">Belum ada kelas</option>
                ) : (
                  availableClasses.map((c) => (
                    <option key={c} value={c}>
                      Kelas {c}
                    </option>
                  ))
                )}
              </select>
            )}
          </div>
        </div>

        {/* Appearance & Export Action Bar */}
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3 pt-3 border-t border-slate-100">
          <div className="flex flex-wrap items-center gap-3 text-xs">
            <div
              className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-100 p-0.5"
              role="group"
              aria-label="Tema tampilan matriks"
            >
              <button
                type="button"
                onClick={() => setVisualTheme('modern')}
                className={`min-h-[36px] sm:min-h-0 px-2.5 py-1 rounded-md font-semibold transition-colors whitespace-nowrap ${
                  visualTheme === 'modern'
                    ? 'bg-white text-indigo-700 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Warna Modern
              </button>
              <button
                type="button"
                onClick={() => setVisualTheme('formal')}
                className={`min-h-[36px] sm:min-h-0 px-2.5 py-1 rounded-md font-semibold transition-colors whitespace-nowrap ${
                  visualTheme === 'formal'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Resmi Hitam-Putih
              </button>
            </div>

            <label className="inline-flex items-center gap-1.5 text-slate-700 font-medium cursor-pointer min-h-[36px]">
              <input
                type="checkbox"
                checked={showTimeSlots}
                onChange={(e) => setShowTimeSlots(e.target.checked)}
                className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
              />
              <span>Jam / Waktu</span>
            </label>

            <label className="inline-flex items-center gap-1.5 text-slate-700 font-medium cursor-pointer min-h-[36px]">
              <input
                type="checkbox"
                checked={showKop}
                onChange={(e) => setShowKop(e.target.checked)}
                className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
              />
              <span>Kop Surat</span>
            </label>

            <label className="inline-flex items-center gap-1.5 text-slate-700 font-medium cursor-pointer min-h-[36px]">
              <input
                type="checkbox"
                checked={showSignature}
                onChange={(e) => setShowSignature(e.target.checked)}
                className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-600"
              />
              <span>Tanda Tangan</span>
            </label>

            <select
              value={paperSize}
              onChange={(e) => setPaperSize(e.target.value as PaperSizeId)}
              aria-label="Ukuran kertas matriks jadwal"
              className="compact-select min-h-[36px] sm:min-h-0 px-2.5 py-1 text-xs font-semibold border border-slate-200 rounded-lg bg-white text-slate-700 focus:outline-none focus:border-indigo-600"
            >
              {PAPER_SIZES.map((sz) => (
                <option key={sz} value={sz}>
                  {sz} Landscape
                </option>
              ))}
            </select>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={Boolean(exportingKind)}
              onClick={() =>
                runExport(
                  'png',
                  () => exportScheduleMatrixToPng(buildExportPayload()),
                  'Gambar PNG HD Matriks Jadwal berhasil diunduh.'
                )
              }
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 sm:py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 shadow-xs"
            >
              <ImageDown className="w-4 h-4 shrink-0" />
              <span>{exportingKind === 'png' ? 'Memproses...' : 'Unduh PNG (HD)'}</span>
            </button>

            <button
              type="button"
              disabled={Boolean(exportingKind)}
              onClick={() =>
                runExport(
                  'pdf',
                  () => exportScheduleMatrixToPdf(buildExportPayload()),
                  'Dokumen PDF Matriks Jadwal berhasil diunduh.'
                )
              }
              className="app-pressable min-h-[44px] sm:min-h-0 px-3.5 py-2 sm:py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:opacity-60 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <FileText className="w-4 h-4 shrink-0" />
              <span>{exportingKind === 'pdf' ? 'Memproses...' : 'Unduh PDF'}</span>
            </button>

            <button
              type="button"
              disabled={Boolean(exportingKind)}
              onClick={() =>
                runExport(
                  'word',
                  () => exportScheduleMatrixToWordDoc(buildExportPayload()),
                  'Dokumen Word (.doc) Matriks Jadwal diunduh.'
                )
              }
              className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg border border-sky-200 bg-sky-50 hover:bg-sky-100 disabled:opacity-60 text-sky-800 text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <FileType2 className="w-4 h-4 shrink-0" />
              <span>Word</span>
            </button>

            <button
              type="button"
              disabled={Boolean(exportingKind)}
              onClick={() =>
                runExport(
                  'print',
                  () => printScheduleMatrixExact(buildExportPayload()),
                  'Menyiapkan tampilan cetak matriks jadwal...'
                )
              }
              className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 disabled:opacity-60 text-white text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <Printer className="w-4 h-4 shrink-0" />
              <span>Cetak</span>
            </button>

            {(caps.isAdmin || caps.isPrincipal) &&
              groupMode === 'teacher' &&
              availableTeachers.length > 1 && (
                <button
                  type="button"
                  disabled={Boolean(exportingKind)}
                  onClick={() =>
                    runExport(
                      'pdf-all',
                      () =>
                        exportAllTeachersMatrixToPdf({
                          db,
                          schedules: periodSchedules,
                          visualTheme,
                          showKop,
                          showTimeSlots,
                          showSignature,
                          paperSize,
                          filenameBase: `Matriks_Jadwal_Semua_Guru_${getTodayISO()}`,
                          signaturePosition: sigPos,
                        }),
                      `PDF Matriks untuk ${availableTeachers.length} guru berhasil diunduh.`
                    )
                  }
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg border border-indigo-200 bg-indigo-50 hover:bg-indigo-100 disabled:opacity-60 text-indigo-800 text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
                >
                  <Layers className="w-4 h-4 shrink-0" />
                  <span>
                    {exportingKind === 'pdf-all'
                      ? 'Menyusun...'
                      : `PDF Semua Guru (${availableTeachers.length})`}
                  </span>
                </button>
              )}
          </div>
        </div>
      </div>

      {/* Selected Block Quick Actions Bar */}
      {selectedBlock && (
        <div className="px-4 sm:px-5 py-2.5 bg-indigo-50 border-b border-indigo-200 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="text-indigo-950 font-medium">
            <span className="font-bold">{selectedBlock.day}</span>
            <span aria-hidden="true"> · </span>
            <span className="font-mono-tabular">Jam {selectedBlock.jamKe}</span>
            <span aria-hidden="true"> · </span>
            <span className="font-bold">{selectedBlock.className}</span>
            <span aria-hidden="true"> · </span>
            <span>{selectedBlock.subject}</span>
            {selectedBlock.room ? ` (${selectedBlock.room})` : ''}
          </div>
          <div className="flex items-center gap-1.5">
            {caps.canWriteJournals &&
              roleScope.canWriteJournalFor(selectedBlock.className, selectedBlock.subject) &&
              onCreateJournalFromSchedule && (
                <button
                  type="button"
                  onClick={() => onCreateJournalFromSchedule(selectedBlock)}
                  className="px-2.5 py-1.5 rounded-md bg-indigo-600 hover:bg-indigo-700 text-white font-semibold inline-flex items-center gap-1"
                >
                  <ClipboardPlus className="w-3.5 h-3.5" />
                  Isi Jurnal
                </button>
              )}
            {caps.canManageSchedules &&
              (caps.isAdmin || roleScope.isOwnSchedule(selectedBlock)) &&
              onEditSchedule && (
                <button
                  type="button"
                  onClick={() => onEditSchedule(selectedBlock)}
                  className="px-2.5 py-1.5 rounded-md border border-indigo-200 bg-white hover:bg-indigo-100 text-indigo-800 font-semibold inline-flex items-center gap-1"
                >
                  <Pencil className="w-3.5 h-3.5" />
                  Edit Jadwal
                </button>
              )}
            <button
              type="button"
              onClick={() => setSelectedBlock(null)}
              aria-label="Tutup aksi slot jadwal"
              className="p-1.5 rounded-md text-indigo-700 hover:bg-indigo-100"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      {/* Live Preview Canvas */}
      <div className="p-3 sm:p-5 bg-slate-50/70">
        {matrixSchedules.length === 0 ? (
          <div className="bg-white border border-slate-200 rounded-xl p-10 text-center space-y-2">
            <FileDown className="w-8 h-8 text-slate-300 mx-auto" />
            <p className="text-sm font-semibold text-slate-700">
              Belum ada data jadwal untuk ditampilkan dalam matriks mingguan.
            </p>
            <p className="text-xs text-slate-500">
              Tambahkan atau impor jadwal mengajar terlebih dahulu, atau ubah pilihan guru/kelas di atas.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto table-scroll pb-1">
            <div
              className={`print-area min-w-[880px] mx-auto bg-white p-5 sm:p-7 ${
                isFormal
                  ? 'border border-slate-300'
                  : 'border border-slate-200 rounded-2xl shadow-xs'
              }`}
            >
              {/* Optional Kop Surat Preview (exact 1:1 match with official Laporan Resmi Kop Surat) */}
              {showKop && (() => {
                const kopLeftSize = Math.max(28, Math.min(150, settings.kopSurat.logoLeftSize ?? 72));
                const kopRightSize = Math.max(28, Math.min(150, settings.kopSurat.logoRightSize ?? 72));
                const kopLineSpacing = normalizeKopLineSpacing(settings.kopSurat.lineSpacing);
                return (
                  <div
                    data-kop-wrapper="true"
                    style={{
                      borderBottom: '4px double #000000',
                      paddingBottom: '10px',
                      marginBottom: '16px',
                      color: '#000000',
                    }}
                  >
                    <table data-layout-table="true" style={{ width: '100%', borderCollapse: 'collapse' }}>
                      <tbody>
                        <tr>
                          <td
                            style={{
                              width: `${Math.max(76, kopLeftSize + 14)}px`,
                              textAlign: 'center',
                              verticalAlign: 'middle',
                              padding: '0 6px',
                              border: 'none',
                            }}
                          >
                            {settings.kopSurat.logoLeft && (
                              <img
                                src={settings.kopSurat.logoLeft}
                                alt="Logo Instansi Kiri"
                                style={{
                                  width: `${kopLeftSize}px`,
                                  height: `${kopLeftSize}px`,
                                  objectFit: 'contain',
                                  display: 'inline-block',
                                }}
                              />
                            )}
                          </td>
                          <td
                            style={{
                              fontFamily: getPrintFontCss(settings.kopSurat.fontFamily),
                              verticalAlign: 'middle',
                              lineHeight: `${Math.round(kopLineSpacing * 100)}%`,
                              padding: '0 4px',
                              border: 'none',
                            }}
                          >
                            {KOP_LINE_KEYS.map((key, idx) => {
                              const text = settings.kopSurat[key];
                              if (!text) return null;
                              const s = resolveKopLineStyle(settings.kopSurat, key);
                              return (
                                <div
                                  key={key}
                                  style={{
                                    margin: 0,
                                    padding: 0,
                                    lineHeight: `${Math.round(kopLineSpacing * 100)}%`,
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
                                </div>
                              );
                            })}
                          </td>
                          <td
                            style={{
                              width: `${Math.max(76, kopRightSize + 14)}px`,
                              textAlign: 'center',
                              verticalAlign: 'middle',
                              padding: '0 6px',
                              border: 'none',
                            }}
                          >
                            {settings.kopSurat.logoRight && (
                              <img
                                src={settings.kopSurat.logoRight}
                                alt="Logo Sekolah Kanan"
                                style={{
                                  width: `${kopRightSize}px`,
                                  height: `${kopRightSize}px`,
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
                );
              })()}

              {/* Header Banner */}
              {isFormal ? (
                <div className="text-center mb-4">
                  <h3 className="text-xl font-extrabold text-slate-950 font-display">
                    {targetTitle}
                  </h3>
                  <p className="text-xs text-slate-600 mt-1 tabular-nums">
                    {[
                      targetSubtitle,
                      matchedTeacherMeta?.nip ? `NIP. ${matchedTeacherMeta.nip}` : '',
                      `TA ${session.academicYear} · Semester ${session.semester}`,
                      `${matrixModel.totalJp} JP/Minggu`,
                    ]
                      .filter(Boolean)
                      .join(' · ')}
                  </p>
                </div>
              ) : (
                <div className="rounded-xl bg-gradient-to-r from-indigo-950 via-indigo-900 to-indigo-800 text-white px-5 py-4 mb-4 flex items-center justify-between gap-4">
                  <div className="min-w-0">
                    <p className="text-[11px] font-bold tracking-wide text-indigo-200 uppercase truncate">
                      {settings.schoolName} · Jadwal Mengajar Mingguan · TA {session.academicYear} ({session.semester})
                    </p>
                    <h3 className="text-xl font-extrabold font-display tracking-tight truncate mt-0.5">
                      {targetTitle}
                    </h3>
                    <p className="text-xs text-indigo-100 truncate mt-0.5">
                      {[
                        targetSubtitle,
                        matchedTeacherMeta?.nip ? `NIP. ${matchedTeacherMeta.nip}` : '',
                      ]
                        .filter(Boolean)
                        .join(' · ')}
                    </p>
                  </div>

                  <div className="grid grid-cols-3 divide-x divide-white/15 bg-white/10 border border-white/15 rounded-lg px-2 py-2 shrink-0 text-center">
                    <div className="px-3">
                      <p className="text-base font-extrabold font-mono-tabular">
                        {matrixModel.totalJp} JP
                      </p>
                      <p className="text-[10px] text-indigo-200 font-semibold">Beban Jam</p>
                    </div>
                    <div className="px-3">
                      <p className="text-base font-extrabold font-mono-tabular">
                        {matrixModel.totalSessions}x
                      </p>
                      <p className="text-[10px] text-indigo-200 font-semibold">Pertemuan</p>
                    </div>
                    <div className="px-3">
                      <p className="text-base font-extrabold font-mono-tabular">
                        {matrixModel.uniqueClasses.length}
                      </p>
                      <p className="text-[10px] text-indigo-200 font-semibold">Kelas</p>
                    </div>
                  </div>
                </div>
              )}

              {/* Weekly Timetable Grid Table */}
              <div
                className={`overflow-hidden ${
                  isFormal
                    ? 'border-2 border-slate-900'
                    : 'border border-slate-300 rounded-xl'
                }`}
              >
                <table className="w-full border-collapse table-fixed">
                  <thead>
                    <tr className="bg-slate-100 border-b border-slate-300">
                      <th className="w-28 bg-slate-200/80 border-r border-slate-300 py-2.5 px-2 text-center">
                        <div className="text-xs font-extrabold text-slate-900">HARI</div>
                        {showTimeSlots && (
                          <div className="text-[10px] font-medium text-slate-600">Jam / Waktu</div>
                        )}
                      </th>
                      {matrixModel.periods.map((col) => (
                        <th
                          key={col.period}
                          className="border-r last:border-r-0 border-slate-300 py-2 px-1 text-center"
                        >
                          <div className="text-sm font-extrabold text-slate-900 font-mono-tabular">
                            {col.period}
                          </div>
                          {showTimeSlots && col.timeRange && (
                            <div className="text-[9.5px] font-medium text-slate-500 font-mono-tabular whitespace-nowrap mt-0.5">
                              {col.timeRange}
                            </div>
                          )}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-300">
                    {matrixModel.rows.map((row) => (
                      <tr key={row.day}>
                        <td className="bg-slate-50 border-r border-slate-300 py-3 px-2 text-center align-middle">
                          {!isFormal && (
                            <span className="inline-block px-1.5 py-0.5 rounded bg-indigo-100 text-indigo-800 text-[10px] font-extrabold font-mono-tabular mb-1">
                              {row.shortCode}
                            </span>
                          )}
                          <div className="text-sm font-bold text-slate-900">{row.day}</div>
                          {!isFormal && row.totalJp > 0 && (
                            <div className="text-[10px] text-slate-500 font-medium tabular-nums mt-0.5">
                              {row.totalJp} JP
                            </div>
                          )}
                        </td>

                        {row.cells.map((cell) => {
                          if (cell.blocks.length === 0) {
                            return (
                              <td
                                key={`${row.day}-${cell.startPeriod}`}
                                colSpan={cell.colSpan}
                                className={`border-r last:border-r-0 border-slate-200 p-1.5 h-24 ${
                                  isFormal ? 'bg-white' : 'bg-slate-50/40'
                                }`}
                              />
                            );
                          }

                          return (
                            <td
                              key={`${row.day}-${cell.startPeriod}`}
                              colSpan={cell.colSpan}
                              className="border-r last:border-r-0 border-slate-300 bg-white p-1.5 align-middle h-24"
                            >
                              <div className="space-y-1">
                                {cell.blocks.map((block) => {
                                  const pal = isFormal ? FORMAL_BW_PALETTE : block.palette;
                                  const cornerLeft =
                                    groupMode === 'class'
                                      ? block.schedule.className
                                      : getSubjectCode(block.schedule.subject);
                                  const primaryText =
                                    groupMode === 'class'
                                      ? block.schedule.subject
                                      : block.schedule.className;
                                  const secondaryText =
                                    groupMode === 'teacher'
                                      ? block.schedule.subject
                                      : block.schedule.teacherName || block.schedule.subject;
                                  const isSelected = selectedBlock?.id === block.schedule.id;

                                  return (
                                    <button
                                      key={`${block.schedule.id}-${block.startPeriod}`}
                                      type="button"
                                      onClick={() => setSelectedBlock(block.schedule)}
                                      style={{
                                        backgroundColor: pal.bg,
                                        borderColor: isSelected ? '#4f46e5' : pal.border,
                                        borderTopColor: isFormal ? '#0f172a' : pal.topBar,
                                      }}
                                      className={`w-full text-left border transition-transform hover:scale-[1.01] focus:outline-none ${
                                        isFormal
                                          ? 'px-2 py-2 border-slate-800'
                                          : 'rounded-lg border-t-[3px] px-2.5 py-2'
                                      } ${isSelected ? 'ring-2 ring-indigo-600/40' : ''}`}
                                      title={`${block.schedule.subject} · ${block.schedule.className} · Jam ${block.schedule.jamKe} (${block.schedule.timeRange})`}
                                    >
                                      <div className="flex items-center justify-between gap-1 text-[10px]">
                                        <span
                                          style={{ color: pal.badgeText }}
                                          className="font-bold font-mono-tabular truncate"
                                        >
                                          {cornerLeft}
                                        </span>
                                        {block.schedule.room && (
                                          <span
                                            style={{ color: pal.subColor }}
                                            className="font-medium truncate max-w-[55%]"
                                          >
                                            {block.schedule.room}
                                          </span>
                                        )}
                                      </div>

                                      <div
                                        style={{ color: pal.titleColor }}
                                        className="text-center font-extrabold text-sm sm:text-[15px] leading-tight my-1.5 truncate font-display"
                                      >
                                        {primaryText}
                                      </div>

                                      <div
                                        style={{ color: pal.subColor }}
                                        className="text-center text-[10px] font-semibold truncate"
                                      >
                                        {secondaryText}
                                      </div>
                                    </button>
                                  );
                                })}
                              </div>
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Official Breaks & Friday Notes */}
              {showTimeSlots && matrixModel.timetableNotesLine && (
                <p className="mt-2.5 text-[11px] text-slate-600 font-mono-tabular leading-relaxed">
                  {matrixModel.timetableNotesLine}
                </p>
              )}

              {/* Subject Legend Strip */}
              {!isFormal && matrixModel.uniqueSubjects.length > 0 && (
                <div className="mt-3 px-3.5 py-2 rounded-lg bg-slate-50 border border-slate-200 flex flex-wrap items-center gap-x-4 gap-y-1.5 text-xs text-slate-700">
                  <span className="font-bold text-slate-600">Keterangan Mapel:</span>
                  {matrixModel.uniqueSubjects.map((subj) => {
                    const idx = matrixModel.subjectColorIndex.get(subj.toLowerCase()) ?? 0;
                    const colors = [
                      '#4f46e5',
                      '#059669',
                      '#0284c7',
                      '#d97706',
                      '#7c3aed',
                      '#e11d48',
                      '#0d9488',
                      '#c026d3',
                    ];
                    const dotColor = colors[idx % colors.length];
                    return (
                      <span key={subj} className="inline-flex items-center gap-1.5">
                        <span
                          className="w-2.5 h-2.5 rounded-xs shrink-0"
                          style={{ backgroundColor: dotColor }}
                        />
                        <span className="font-semibold font-mono-tabular">
                          {getSubjectCode(subj)}
                        </span>
                        <span aria-hidden="true">=</span>
                        <span>{subj}</span>
                      </span>
                    );
                  })}
                </div>
              )}

              {/* Optional Interactive Free Drag & 8-Point Resize Signature Preview */}
              {showSignature && (() => {
                const renderSigCard = (
                  sigTarget: 'kepsek' | 'guru',
                  topLabel: string,
                  roleTitle: string,
                  personName: string,
                  personNip: string,
                  sigImage: string,
                  withStamp: boolean,
                  sigPx: number,
                  sigWidthPx: number | undefined,
                  sigOffsetX: number,
                  sigOffsetY: number
                ) => {
                  const mediaKey: 'kepsek-sig' | 'guru-sig' =
                    sigTarget === 'kepsek' ? 'kepsek-sig' : 'guru-sig';
                  const isSigSelected = selectedMedia === mediaKey;
                  const isStampSelected = selectedMedia === 'stamp';
                  const stampLeftCss =
                    sigPos.preset === 'tengah'
                      ? `calc(50% - ${23 + Math.round(stampWidthPx / 2) - stampOffsetX}px)`
                      : `${18 - Math.round(stampWidthPx / 2) + stampOffsetX}px`;
                  const stampTopPx = Math.round((72 - stampSizePx) / 2) + stampOffsetY;
                  const isStampStretched = stampWidthPx !== stampSizePx;
                  const isSigStretched = Boolean(sigWidthPx && sigWidthPx > 0);

                  return (
                    <div
                      style={{
                        fontSize: '9.5pt',
                        lineHeight: 1.35,
                        textAlign: sigPos.preset === 'tengah' ? 'center' : 'left',
                      }}
                    >
                      <p style={{ margin: 0 }}>{topLabel}</p>
                      <p style={{ margin: 0 }}>{roleTitle}</p>
                      <div
                        style={{
                          position: 'relative',
                          height: '72px',
                          margin: '4px 0',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: sigPos.preset === 'tengah' ? 'center' : 'flex-start',
                          overflow: 'visible',
                        }}
                      >
                        {withStamp && stampImage && (
                          <>
                            <img
                              src={stampImage}
                              alt="Stempel Sekolah"
                              draggable={false}
                              style={{
                                position: 'absolute',
                                left: stampLeftCss,
                                top: `${stampTopPx}px`,
                                width: `${stampWidthPx}px`,
                                height: `${stampSizePx}px`,
                                objectFit: isStampStretched ? 'fill' : 'contain',
                                opacity: 0.85,
                                mixBlendMode: 'multiply',
                                pointerEvents: 'none',
                                zIndex: 1,
                              }}
                            />
                            <div
                              data-export-ignore="true"
                              onPointerDown={(e) => startMediaInteraction('move-stamp', 'stamp', e)}
                              onClick={(e) => {
                                e.stopPropagation();
                                setSelectedMedia('stamp');
                              }}
                              title="Seret bebas posisi stempel; tarik sudut/sisi untuk ubah ukuran bebas"
                              style={{
                                position: 'absolute',
                                left: stampLeftCss,
                                top: `${stampTopPx}px`,
                                width: `${stampWidthPx}px`,
                                height: `${stampSizePx}px`,
                                zIndex: isStampSelected ? 25 : 4,
                                touchAction: 'none',
                              }}
                              className={`no-print group/stamp cursor-move rounded transition-all ${
                                isStampSelected
                                  ? 'ring-2 ring-emerald-600 bg-emerald-500/5'
                                  : 'ring-1 ring-dashed ring-emerald-500/35 group-hover/sigzone:ring-emerald-500/75 hover:ring-2 hover:ring-emerald-600'
                              }`}
                            >
                              <span
                                className={`absolute -top-5 left-1/2 -translate-x-1/2 px-1.5 py-0.5 rounded bg-emerald-600 text-white text-[10px] font-sans font-semibold whitespace-nowrap pointer-events-none transition-opacity tabular-nums ${
                                  isStampSelected ? 'opacity-100' : 'opacity-0 group-hover/stamp:opacity-100'
                                }`}
                              >
                                Stempel ({stampWidthPx}×{stampSizePx}px)
                              </span>
                              {renderTransformHandles(
                                'resize-stamp',
                                'stamp',
                                'emerald',
                                isStampSelected,
                                'group-hover/stamp:opacity-100'
                              )}
                            </div>
                          </>
                        )}
                        {sigImage && (
                          <div
                            data-sig-media-item="true"
                            style={{
                              position: 'relative',
                              left: `${sigOffsetX}px`,
                              top: `${sigOffsetY}px`,
                              zIndex: isSigSelected ? 24 : 5,
                              display: 'inline-block',
                              lineHeight: 0,
                            }}
                          >
                            <img
                              src={sigImage}
                              alt={`TTD ${personName}`}
                              draggable={false}
                              style={
                                isSigStretched
                                  ? {
                                      display: 'block',
                                      width: `${sigWidthPx}px`,
                                      height: `${sigPx}px`,
                                      maxWidth: 'none',
                                      objectFit: 'fill',
                                      pointerEvents: 'none',
                                    }
                                  : {
                                      display: 'block',
                                      height: `${sigPx}px`,
                                      maxWidth: `${Math.round(sigPx * 2.85)}px`,
                                      objectFit: 'contain',
                                      pointerEvents: 'none',
                                    }
                              }
                            />
                            <div
                              data-export-ignore="true"
                              onPointerDown={(e) =>
                                startMediaInteraction(
                                  sigTarget === 'kepsek' ? 'move-kepsek-sig' : 'move-guru-sig',
                                  mediaKey,
                                  e
                                )
                              }
                              onClick={(e) => {
                                e.stopPropagation();
                                setSelectedMedia(mediaKey);
                              }}
                              title={`Seret bebas posisi TTD ${
                                sigTarget === 'kepsek' ? 'Kepala Sekolah' : 'Guru'
                              }; tarik sudut/sisi untuk ubah ukuran bebas`}
                              style={{ touchAction: 'none' }}
                              className={`no-print group/sig absolute inset-0 cursor-move rounded transition-all ${
                                isSigSelected
                                  ? 'ring-2 ring-indigo-600 bg-indigo-500/5'
                                  : 'ring-1 ring-dashed ring-indigo-400/35 group-hover/sigzone:ring-indigo-400/75 hover:ring-2 hover:ring-indigo-600'
                              }`}
                            >
                              <span
                                className={`absolute -top-5 left-0 px-1.5 py-0.5 rounded bg-indigo-600 text-white text-[10px] font-sans font-semibold whitespace-nowrap pointer-events-none transition-opacity tabular-nums ${
                                  isSigSelected ? 'opacity-100' : 'opacity-0 group-hover/sig:opacity-100'
                                }`}
                              >
                                {sigTarget === 'kepsek' ? 'TTD Kepsek' : 'TTD Guru'} (
                                {isSigStretched ? `${sigWidthPx}×${sigPx}px` : `${sigPx}px`})
                              </span>
                              {renderTransformHandles(
                                sigTarget === 'kepsek' ? 'resize-kepsek-sig' : 'resize-guru-sig',
                                mediaKey,
                                'indigo',
                                isSigSelected,
                                'group-hover/sig:opacity-100'
                              )}
                            </div>
                          </div>
                        )}
                      </div>
                      <p style={{ margin: 0, fontWeight: 700, textDecoration: 'underline', textUnderlineOffset: '2px' }}>
                        {personName}
                      </p>
                      <p style={{ margin: 0 }}>NIP. {personNip || '-'}</p>
                    </div>
                  );
                };

                const renderInteractiveBlock = (
                  target: 'kepsek' | 'guru',
                  extraStyle?: React.CSSProperties
                ) => {
                  const isKepsek = target === 'kepsek';
                  const blockKey: MatrixSigElementKey = isKepsek ? 'kepsek-block' : 'guru-block';
                  const isBlockSelected = selectedMedia === blockKey;
                  const blockWidthPx = isKepsek ? kepsekBlockWidthPx : guruBlockWidthPx;
                  const isDraggingBlock =
                    activeInteraction?.kind === 'block' && activeInteraction.target === target;

                  return (
                    <div
                      data-sig-block={target}
                      onPointerDown={(e) => handleSigPointerDown(target, e)}
                      onClick={(e) => {
                        e.stopPropagation();
                        setSelectedMedia(blockKey);
                      }}
                      title={`Seret bebas blok ${isKepsek ? 'Kepala Sekolah' : 'Guru'}; tarik sisi kiri/kanan untuk ubah lebar blok`}
                      style={{
                        width: `${blockWidthPx}px`,
                        cursor: isDraggingBlock ? 'grabbing' : 'grab',
                        userSelect: 'none',
                        touchAction: 'none',
                        position: 'relative',
                        padding: '4px',
                        borderRadius: '6px',
                        ...extraStyle,
                      }}
                      className="group/block"
                    >
                      <div
                        data-export-ignore="true"
                        className={`no-print pointer-events-none absolute inset-0 rounded-md transition-all ${
                          isBlockSelected
                            ? 'ring-2 ring-indigo-600 bg-indigo-500/[0.03]'
                            : 'ring-1 ring-transparent group-hover/block:ring-indigo-500 group-hover/block:ring-dashed'
                        }`}
                      />
                      <span
                        data-export-ignore="true"
                        className={`no-print transition-opacity absolute -top-5 left-0 px-1.5 py-0.5 rounded bg-indigo-600 text-white text-[10px] font-sans font-semibold whitespace-nowrap pointer-events-none tabular-nums z-30 ${
                          isBlockSelected ? 'opacity-100' : 'opacity-0 group-hover/block:opacity-100'
                        }`}
                      >
                        Blok {isKepsek ? 'Kepsek' : 'Guru'} ({isKepsek ? sigPos.principalX : sigPos.teacherX}%, {isKepsek ? sigPos.principalY : sigPos.teacherY}px · {blockWidthPx}px)
                      </span>
                      <button
                        type="button"
                        data-export-ignore="true"
                        onPointerDown={(e) => startBlockWidthResize(target, 'w', e)}
                        onClick={(e) => e.stopPropagation()}
                        title="Tarik kiri/kanan untuk ubah lebar blok teks"
                        style={{ touchAction: 'none' }}
                        className={`no-print absolute -left-2 top-1/2 -translate-y-1/2 w-3.5 h-7 flex items-center justify-center cursor-ew-resize z-30 transition-opacity ${
                          isBlockSelected ? 'opacity-100' : 'opacity-0 group-hover/block:opacity-100'
                        }`}
                        aria-label={`Ubah lebar kiri blok ${isKepsek ? 'Kepala Sekolah' : 'Guru'}`}
                      >
                        <span className="w-1 h-4 rounded-full bg-white border border-indigo-600 shadow-xs block" />
                      </button>
                      <button
                        type="button"
                        data-export-ignore="true"
                        onPointerDown={(e) => startBlockWidthResize(target, 'e', e)}
                        onClick={(e) => e.stopPropagation()}
                        title="Tarik kiri/kanan untuk ubah lebar blok teks"
                        style={{ touchAction: 'none' }}
                        className={`no-print absolute -right-2 top-1/2 -translate-y-1/2 w-3.5 h-7 flex items-center justify-center cursor-ew-resize z-30 transition-opacity ${
                          isBlockSelected ? 'opacity-100' : 'opacity-0 group-hover/block:opacity-100'
                        }`}
                        aria-label={`Ubah lebar kanan blok ${isKepsek ? 'Kepala Sekolah' : 'Guru'}`}
                      >
                        <span className="w-1 h-4 rounded-full bg-white border border-indigo-600 shadow-xs block" />
                      </button>
                      {isKepsek
                        ? renderSigCard(
                            'kepsek',
                            'Mengetahui,',
                            settings.principalTitle,
                            settings.principalName,
                            settings.principalNip,
                            showSignatureImage ? settings.principalSignatureImage : '',
                            stampOnKepsek,
                            kepsekSigSizePx,
                            kepsekSigWidthPx,
                            kepsekSigOffsetX,
                            kepsekSigOffsetY
                          )
                        : renderSigCard(
                            'guru',
                            `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
                            activeSigner.roleLabel,
                            activeSigner.name,
                            activeSigner.nip,
                            showSignatureImage ? activeSigner.signatureImage : '',
                            stampOnGuru,
                            guruSigSizePx,
                            guruSigWidthPx,
                            guruSigOffsetX,
                            guruSigOffsetY
                          )}
                    </div>
                  );
                };

                const freeMinHeight = Math.max(
                  210,
                  Math.max(sigPos.principalY, sigPos.teacherY) +
                    Math.max(150, kepsekSigSizePx + 96, guruSigSizePx + 96, stampSizePx + 96)
                );

                return (
                  <div
                    data-sig-zone="true"
                    onClick={() => setSelectedMedia(null)}
                    className="group/sigzone relative mt-5 pt-2"
                  >
                    {/* Preview-only Free Drag & Resize Bar (excluded from Print & Exports) */}
                    <div
                      data-export-ignore="true"
                      onClick={(e) => e.stopPropagation()}
                      className="no-print mb-2 px-2.5 py-1.5 rounded-lg border border-dashed border-indigo-200 bg-indigo-50/50 flex flex-wrap items-center justify-between gap-2 text-[11px] font-sans text-slate-600"
                    >
                      <div className="flex flex-wrap items-center gap-1 min-w-0">
                        <span className="font-semibold text-indigo-900 mr-1">
                          Atur Bebas:
                        </span>
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedMedia((prev) =>
                              prev === 'kepsek-block' ? null : 'kepsek-block'
                            )
                          }
                          className={`px-2 py-0.5 rounded font-medium transition-colors whitespace-nowrap ${
                            selectedMedia === 'kepsek-block'
                              ? 'bg-indigo-600 text-white'
                              : 'bg-white border border-slate-200 text-slate-700 hover:bg-indigo-50'
                          }`}
                        >
                          Blok Kepsek
                        </button>
                        {showSignatureImage && settings.principalSignatureImage && (
                          <button
                            type="button"
                            onClick={() =>
                              setSelectedMedia((prev) =>
                                prev === 'kepsek-sig' ? null : 'kepsek-sig'
                              )
                            }
                            className={`px-2 py-0.5 rounded font-medium transition-colors whitespace-nowrap ${
                              selectedMedia === 'kepsek-sig'
                                ? 'bg-indigo-600 text-white'
                                : 'bg-white border border-slate-200 text-slate-700 hover:bg-indigo-50'
                            }`}
                          >
                            TTD Kepsek
                          </button>
                        )}
                        {sigPos.showStamp && stampImage && (
                          <button
                            type="button"
                            onClick={() =>
                              setSelectedMedia((prev) => (prev === 'stamp' ? null : 'stamp'))
                            }
                            className={`px-2 py-0.5 rounded font-medium transition-colors whitespace-nowrap ${
                              selectedMedia === 'stamp'
                                ? 'bg-emerald-600 text-white'
                                : 'bg-white border border-slate-200 text-slate-700 hover:bg-emerald-50'
                            }`}
                          >
                            Stempel
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() =>
                            setSelectedMedia((prev) =>
                              prev === 'guru-block' ? null : 'guru-block'
                            )
                          }
                          className={`px-2 py-0.5 rounded font-medium transition-colors whitespace-nowrap ${
                            selectedMedia === 'guru-block'
                              ? 'bg-indigo-600 text-white'
                              : 'bg-white border border-slate-200 text-slate-700 hover:bg-indigo-50'
                          }`}
                        >
                          Blok Guru
                        </button>
                        {showSignatureImage && activeSigner.signatureImage && (
                          <button
                            type="button"
                            onClick={() =>
                              setSelectedMedia((prev) =>
                                prev === 'guru-sig' ? null : 'guru-sig'
                              )
                            }
                            className={`px-2 py-0.5 rounded font-medium transition-colors whitespace-nowrap ${
                              selectedMedia === 'guru-sig'
                                ? 'bg-indigo-600 text-white'
                                : 'bg-white border border-slate-200 text-slate-700 hover:bg-indigo-50'
                            }`}
                          >
                            TTD Guru
                          </button>
                        )}
                      </div>

                      <div className="flex flex-wrap items-center gap-1.5 tabular-nums">
                        {selectedMedia === 'kepsek-sig' && (
                          <span className="text-indigo-800 font-medium">
                            {kepsekSigWidthPx ? `${kepsekSigWidthPx}×${kepsekSigSizePx}px` : `${kepsekSigSizePx}px`} · ({kepsekSigOffsetX}, {kepsekSigOffsetY})
                          </span>
                        )}
                        {selectedMedia === 'guru-sig' && (
                          <span className="text-indigo-800 font-medium">
                            {guruSigWidthPx ? `${guruSigWidthPx}×${guruSigSizePx}px` : `${guruSigSizePx}px`} · ({guruSigOffsetX}, {guruSigOffsetY})
                          </span>
                        )}
                        {selectedMedia === 'stamp' && (
                          <span className="text-emerald-800 font-medium">
                            {stampWidthPx}×{stampSizePx}px · ({stampOffsetX}, {stampOffsetY})
                          </span>
                        )}
                        {selectedMedia === 'kepsek-block' && (
                          <span className="text-indigo-800 font-medium">
                            X {sigPos.principalX}% · Y {sigPos.principalY}px · L {kepsekBlockWidthPx}px
                          </span>
                        )}
                        {selectedMedia === 'guru-block' && (
                          <span className="text-indigo-800 font-medium">
                            X {sigPos.teacherX}% · Y {sigPos.teacherY}px · L {guruBlockWidthPx}px
                          </span>
                        )}
                        {!selectedMedia && (
                          <span className="text-[10.5px] text-slate-500">
                            Seret langsung teks/TTD/stempel &amp; tarik sudut/sisi untuk ubah ukuran
                          </span>
                        )}

                        {selectedMedia && (
                          <button
                            type="button"
                            onClick={() => {
                              if (selectedMedia === 'kepsek-sig') {
                                updateSigPos({
                                  principalSignatureSize: 64,
                                  principalSignatureWidth: undefined,
                                  principalSigOffsetX: 0,
                                  principalSigOffsetY: 0,
                                });
                              } else if (selectedMedia === 'guru-sig') {
                                updateSigPos({
                                  teacherSignatureSize: 64,
                                  teacherSignatureWidth: undefined,
                                  teacherSigOffsetX: 0,
                                  teacherSigOffsetY: 0,
                                });
                              } else if (selectedMedia === 'stamp') {
                                updateSigPos({
                                  stampSize: 78,
                                  stampWidth: undefined,
                                  stampOffsetX: -28,
                                  stampOffsetY: 0,
                                });
                              } else if (selectedMedia === 'kepsek-block') {
                                updateSigPos({
                                  principalX: 8,
                                  principalY: 0,
                                  principalBlockWidth: undefined,
                                });
                              } else if (selectedMedia === 'guru-block') {
                                updateSigPos({
                                  teacherX: 62,
                                  teacherY: 0,
                                  teacherBlockWidth: undefined,
                                });
                              }
                            }}
                            className="px-2 py-0.5 rounded bg-white border border-slate-200 hover:bg-slate-50 text-slate-700 font-semibold whitespace-nowrap"
                          >
                            Reset Objek
                          </button>
                        )}

                        {stampImage && (
                          <label className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-slate-200 text-slate-700 font-medium cursor-pointer whitespace-nowrap">
                            <input
                              type="checkbox"
                              checked={sigPos.showStamp}
                              onChange={(e) => updateSigPos({ showStamp: e.target.checked })}
                              className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-600"
                            />
                            <span>Stempel</span>
                          </label>
                        )}

                        <button
                          type="button"
                          onClick={handleResetSigPos}
                          title="Kembalikan tata letak tanda tangan ke bawaan"
                          className="px-2 py-0.5 rounded bg-white border border-slate-200 hover:bg-slate-50 text-slate-700 font-semibold inline-flex items-center gap-1 whitespace-nowrap"
                        >
                          <RotateCcw className="w-3 h-3" />
                          <span>Reset</span>
                        </button>

                        <button
                          type="button"
                          onClick={handleSaveSigPos}
                          className={`px-2.5 py-0.5 rounded font-semibold inline-flex items-center gap-1 whitespace-nowrap transition-colors ${
                            hasUnsavedSigChanges
                              ? 'bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs'
                              : 'bg-emerald-50 border border-emerald-200 text-emerald-700 hover:bg-emerald-100'
                          }`}
                        >
                          {hasUnsavedSigChanges ? (
                            <>
                              <Save className="w-3 h-3" />
                              <span>Simpan Posisi</span>
                            </>
                          ) : (
                            <>
                              <Check className="w-3 h-3" />
                              <span>Tersimpan</span>
                            </>
                          )}
                        </button>
                      </div>
                    </div>

                    {sigPos.preset === 'bebas' ? (
                      <div
                        ref={sigCanvasRef}
                        data-sig-canvas="true"
                        style={{
                          position: 'relative',
                          minHeight: `${freeMinHeight}px`,
                        }}
                      >
                        {renderInteractiveBlock('kepsek', {
                          position: 'absolute',
                          left: `${sigPos.principalX}%`,
                          top: `${sigPos.principalY}px`,
                          zIndex: selectedMedia === 'kepsek-block' || selectedMedia === 'kepsek-sig' || selectedMedia === 'stamp' ? 20 : 2,
                        })}
                        {renderInteractiveBlock('guru', {
                          position: 'absolute',
                          left: `${sigPos.teacherX}%`,
                          top: `${sigPos.teacherY}px`,
                          zIndex: selectedMedia === 'guru-block' || selectedMedia === 'guru-sig' ? 20 : 2,
                        })}
                      </div>
                    ) : sigPos.preset === 'kiri' || sigPos.preset === 'kanan' ? (
                      <div
                        ref={sigCanvasRef}
                        data-sig-canvas="true"
                        style={{
                          display: 'flex',
                          flexDirection: 'column',
                          alignItems: sigPos.preset === 'kanan' ? 'flex-end' : 'flex-start',
                          gap: '18px',
                          paddingLeft: sigPos.preset === 'kiri' ? '16px' : 0,
                          paddingRight: sigPos.preset === 'kanan' ? '16px' : 0,
                        }}
                      >
                        {renderInteractiveBlock('kepsek')}
                        {renderInteractiveBlock('guru')}
                      </div>
                    ) : (
                      <div ref={sigCanvasRef} data-sig-canvas="true">
                        <table
                          data-layout-table="true"
                          style={{ width: '100%', borderCollapse: 'collapse' }}
                        >
                          <tbody>
                            <tr>
                              <td style={{ width: '50%', paddingLeft: '16px', verticalAlign: 'top', border: 'none' }}>
                                {renderInteractiveBlock(
                                  sigPos.preset === 'kanan-kiri' ? 'guru' : 'kepsek',
                                  sigPos.preset === 'tengah' ? { margin: '0 auto' } : undefined
                                )}
                              </td>
                              <td style={{ width: '50%', paddingLeft: sigPos.preset === 'tengah' ? 0 : '18%', verticalAlign: 'top', border: 'none' }}>
                                {renderInteractiveBlock(
                                  sigPos.preset === 'kanan-kiri' ? 'kepsek' : 'guru',
                                  sigPos.preset === 'tengah' ? { margin: '0 auto' } : undefined
                                )}
                              </td>
                            </tr>
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                );
              })()}

              {/* Clean Footer */}
              <div className="mt-4 pt-2 border-t border-slate-100 flex items-center justify-between text-[11px] text-slate-500">
                <span>
                  Dicetak pada: {formatLongDateId(getTodayISO())} · {settings.schoolName}
                </span>
                <span>
                  TA {session.academicYear} · Semester {session.semester}
                </span>
              </div>
            </div>
          </div>
        )}
      </div>
    </section>
  );
}
