import jsPDF from 'jspdf';
import {
  PaperSizeId,
  PortalDatabase,
  PrintFontFamily,
  SignaturePositionSettings,
  TeachingSchedule,
} from '../types';
import {
  buildWordFreeSigTableHtml,
  drawPdfKopSurat,
  mapPrintFontToPdf,
  PAPER_SIZE_CONFIG,
  printHtmlExactViaIframe,
  resolveActiveSigner,
  resolvePrincipalStampImage,
} from './exportHelpers';
import {
  compositeSignatureMediaToPng,
  fitContainDimensions,
  formatLongDateId,
  getPrintFontCss,
  getTodayISO,
  imageUrlToPngWithMeta,
  KOP_LINE_KEYS,
  normalizeKopLineSpacing,
  PngImageInfo,
  resolveKopLineStyle,
} from './portalHelpers';
import {
  buildScheduleMatrixModel,
  FORMAL_BW_PALETTE,
  MatrixSlotBlock,
  ScheduleMatrixModel,
} from './scheduleMatrixHelpers';

export type MatrixGroupMode = 'teacher' | 'class' | 'all';
export type MatrixVisualTheme = 'modern' | 'formal';

export interface ScheduleMatrixExportOptions {
  db: PortalDatabase;
  schedules: TeachingSchedule[];
  groupMode: MatrixGroupMode;
  targetTitle: string;
  targetSubtitle?: string;
  teacherNip?: string;
  visualTheme: MatrixVisualTheme;
  showKop: boolean;
  showTimeSlots: boolean;
  showSignature: boolean;
  paperSize: PaperSizeId;
  fontFamily?: PrintFontFamily;
  filenameBase: string;
  overrideAccountId?: string;
  signaturePosition?: SignaturePositionSettings;
}

function resolveMatrixSigGeometry(sigPos: SignaturePositionSettings) {
  const kepsekSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.principalSignatureSize ?? sigPos.signatureSize ?? 60)
  );
  const guruSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.teacherSignatureSize ?? sigPos.signatureSize ?? 60)
  );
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
  const stampOnKepsek = Boolean(sigPos.showStamp && (sigPos.stampTarget || 'kepsek') === 'kepsek');
  const stampOnGuru = Boolean(sigPos.showStamp && sigPos.stampTarget === 'guru');
  return {
    kepsekSigSizePx,
    guruSigSizePx,
    kepsekSigWidthPx,
    guruSigWidthPx,
    stampSizePx,
    stampWidthPx,
    kepsekBlockWidthPx,
    guruBlockWidthPx,
    kepsekSigOffsetX: sigPos.principalSigOffsetX ?? 0,
    kepsekSigOffsetY: sigPos.principalSigOffsetY ?? 0,
    guruSigOffsetX: sigPos.teacherSigOffsetX ?? 0,
    guruSigOffsetY: sigPos.teacherSigOffsetY ?? 0,
    stampOffsetX: sigPos.stampOffsetX ?? 0,
    stampOffsetY: sigPos.stampOffsetY ?? 0,
    stampOnKepsek,
    stampOnGuru,
  };
}

function escapeHtml(value: string | number): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getBlockPrimaryText(block: MatrixSlotBlock, groupMode: MatrixGroupMode): string {
  if (groupMode === 'class') return block.schedule.subject;
  return block.schedule.className;
}

function getBlockCornerLeft(block: MatrixSlotBlock, groupMode: MatrixGroupMode): string {
  if (groupMode === 'class') return block.schedule.className;
  return block.subjectCode;
}

function getBlockSecondaryText(block: MatrixSlotBlock, groupMode: MatrixGroupMode): string {
  if (groupMode === 'teacher') {
    return block.schedule.subject;
  }
  return block.schedule.teacherName || block.schedule.subject;
}

function getBlockCornerRight(block: MatrixSlotBlock): string {
  return (block.schedule.room || '').trim();
}

function loadHtmlImage(src: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

function drawRoundedRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number
) {
  const radius = Math.min(r, w / 2, h / 2);
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.lineTo(x + w - radius, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + radius);
  ctx.lineTo(x + w, y + h - radius);
  ctx.quadraticCurveTo(x + w, y + h, x + w - radius, y + h);
  ctx.lineTo(x + radius, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - radius);
  ctx.lineTo(x, y + radius);
  ctx.quadraticCurveTo(x, y, x + radius, y);
  ctx.closePath();
}

function drawTruncatedText(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  y: number,
  maxWidth: number,
  align: CanvasTextAlign = 'left'
) {
  ctx.textAlign = align;
  let out = text;
  if (ctx.measureText(out).width <= maxWidth) {
    ctx.fillText(out, x, y);
    return;
  }
  while (out.length > 1 && ctx.measureText(`${out}…`).width > maxWidth) {
    out = out.slice(0, -1);
  }
  ctx.fillText(out ? `${out}…` : '', x, y);
}

// ---------------------------------------------------------------------------
// 1. High-DPI PNG Exporter (3x crisp vector-drawn canvas)
// ---------------------------------------------------------------------------
export async function exportScheduleMatrixToPng(options: ScheduleMatrixExportOptions) {
  const {
    db,
    schedules,
    groupMode,
    targetTitle,
    targetSubtitle = '',
    teacherNip = '',
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    filenameBase,
    overrideAccountId,
  } = options;

  const { settings, session } = db;
  const model = buildScheduleMatrixModel({
    schedules,
    effectiveDayMode: settings.effectiveDayMode,
    minPeriodCount: 10,
    lessonPeriodSlots: settings.lessonPeriodSlots,
    lessonBreakSlots: settings.lessonBreakSlots,
  });

  const isFormal = visualTheme === 'formal';
  const signer = resolveActiveSigner(db, overrideAccountId);
  const sigPos = options.signaturePosition ?? settings.signaturePosition;
  const sigGeo = resolveMatrixSigGeometry(sigPos);
  const showSigImage = settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, guruSigInfo, stampInfo] =
    await Promise.all([
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoLeft) : Promise.resolve(null),
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoRight) : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(settings.principalSignatureImage)
        : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(signer.signatureImage)
        : Promise.resolve(null),
      showSignature && sigPos.showStamp
        ? imageUrlToPngWithMeta(principalStampImage)
        : Promise.resolve(null),
    ]);

  const [leftLogoImg, rightLogoImg, kepsekSigImg, guruSigImg, stampImg] =
    await Promise.all([
      leftLogoInfo ? loadHtmlImage(leftLogoInfo.dataUrl) : Promise.resolve(null),
      rightLogoInfo ? loadHtmlImage(rightLogoInfo.dataUrl) : Promise.resolve(null),
      kepsekSigInfo ? loadHtmlImage(kepsekSigInfo.dataUrl) : Promise.resolve(null),
      guruSigInfo ? loadHtmlImage(guruSigInfo.dataUrl) : Promise.resolve(null),
      stampInfo ? loadHtmlImage(stampInfo.dataUrl) : Promise.resolve(null),
    ]);

  const logicalW = 1600;
  const marginX = 56;
  const contentW = logicalW - marginX * 2;
  const pngUiScale = contentW / 1020; // Matches ~900-1020px preview sheet width
  const dayColW = 132;
  const periodW = (contentW - dayColW) / model.periods.length;
  const kopLeftPx = Math.max(28, Math.min(150, settings.kopSurat.logoLeftSize ?? 72)) * pngUiScale;
  const kopRightPx = Math.max(28, Math.min(150, settings.kopSurat.logoRightSize ?? 72)) * pngUiScale;
  const kopLineSpacing = normalizeKopLineSpacing(settings.kopSurat.lineSpacing);
  const kopFontCss = getPrintFontCss(settings.kopSurat.fontFamily);
  const preparedKopLines = showKop
    ? KOP_LINE_KEYS.map((key, idx) => {
        const raw = settings.kopSurat[key];
        if (!raw) return null;
        const style = resolveKopLineStyle(settings.kopSurat, key);
        const fontPx = Math.round(style.fontSize * 1.333 * pngUiScale * 10) / 10;
        const lineH = Math.max(10, fontPx * kopLineSpacing);
        const extraTop = key === 'line4' ? Math.round(3 * pngUiScale) : 0;
        return {
          key,
          text: idx < 3 ? raw.toUpperCase() : raw,
          style,
          fontPx,
          lineH,
          extraTop,
        };
      }).filter((item): item is NonNullable<typeof item> => Boolean(item))
    : [];
  const totalKopTextH = preparedKopLines.reduce((sum, l) => sum + l.extraTop + l.lineH, 0);
  const kopContentH = showKop
    ? Math.max(
        totalKopTextH,
        leftLogoImg ? kopLeftPx : 0,
        rightLogoImg ? kopRightPx : 0,
        64 * pngUiScale
      )
    : 0;
  const headerBandH = showKop ? Math.ceil(kopContentH + 16 * pngUiScale) : 0;
  const bannerH = 92;
  const tableHeadH = showTimeSlots ? 66 : 44;

  // Dynamic row heights when overlapping slots stack vertically
  const rowHeights = model.rows.map((row) => {
    const maxStack = row.cells.reduce((m, c) => Math.max(m, c.blocks.length), 1);
    return Math.max(106, maxStack <= 1 ? 110 : maxStack * 62 + 12);
  });
  const totalGridH = tableHeadH + rowHeights.reduce((s, h) => s + h, 0);
  const notesH = showTimeSlots && model.timetableNotesLine ? 24 : 0;
  const legendH = !isFormal && model.uniqueSubjects.length > 0 ? 48 : 0;
  const sigBlockBaseH =
    Math.max(
      148,
      72 +
        Math.max(
          0,
          sigGeo.kepsekSigSizePx - 60,
          sigGeo.guruSigSizePx - 60,
          sigGeo.stampSizePx - 70
        ) +
        96
    ) * pngUiScale;
  const sigMaxOffsetY =
    sigPos.preset === 'bebas'
      ? Math.max(sigPos.principalY, sigPos.teacherY) * pngUiScale
      : sigPos.preset === 'kiri' || sigPos.preset === 'kanan'
      ? 155 * pngUiScale
      : 0;
  const sigH = showSignature ? Math.max(164, Math.ceil(sigMaxOffsetY + sigBlockBaseH)) : 0;
  const footerH = 44;
  const topPad = 42;
  const bottomPad = 30;

  const logicalH =
    topPad +
    headerBandH +
    (showKop ? 18 : 0) +
    bannerH +
    18 +
    totalGridH +
    (notesH > 0 ? notesH + 8 : 0) +
    (legendH > 0 ? legendH + 14 : 0) +
    (sigH > 0 ? sigH + 16 : 0) +
    footerH +
    bottomPad;

  const scale = 2; // 3200px ultra-crisp HD PNG
  const canvas = document.createElement('canvas');
  canvas.width = logicalW * scale;
  canvas.height = Math.ceil(logicalH * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) return;

  ctx.scale(scale, scale);

  // Page Canvas Background
  ctx.fillStyle = isFormal ? '#ffffff' : '#f8fafc';
  ctx.fillRect(0, 0, logicalW, logicalH);

  // Outer card frame in modern mode
  if (!isFormal) {
    ctx.fillStyle = '#ffffff';
    drawRoundedRect(ctx, 24, 20, logicalW - 48, logicalH - 40, 20);
    ctx.fill();
    ctx.strokeStyle = '#e2e8f0';
    ctx.lineWidth = 1.5;
    ctx.stroke();
  }

  let y = topPad;

  // 1. Optional Kop Surat / School Header (exact 1:1 match with official Laporan Resmi Kop Surat)
  if (showKop) {
    const leftColW = Math.max(76 * pngUiScale, kopLeftPx + 14 * pngUiScale);
    const rightColW = Math.max(76 * pngUiScale, kopRightPx + 14 * pngUiScale);

    if (leftLogoImg && leftLogoInfo) {
      const d = fitContainDimensions(leftLogoInfo.width, leftLogoInfo.height, kopLeftPx, kopLeftPx);
      ctx.drawImage(
        leftLogoImg,
        marginX + (leftColW - d.width) / 2,
        y + (kopContentH - d.height) / 2,
        d.width,
        d.height
      );
    }
    if (rightLogoImg && rightLogoInfo) {
      const d = fitContainDimensions(
        rightLogoInfo.width,
        rightLogoInfo.height,
        kopRightPx,
        kopRightPx
      );
      ctx.drawImage(
        rightLogoImg,
        logicalW - marginX - rightColW + (rightColW - d.width) / 2,
        y + (kopContentH - d.height) / 2,
        d.width,
        d.height
      );
    }

    const textLeftX = marginX + leftColW + 6;
    const textRightX = logicalW - marginX - rightColW - 6;
    const textMaxW = Math.max(200, textRightX - textLeftX);
    const textCenterX = (textLeftX + textRightX) / 2;
    let textY = y + Math.max(0, (kopContentH - totalKopTextH) / 2);

    ctx.fillStyle = '#000000';
    ctx.textBaseline = 'middle';

    preparedKopLines.forEach((item) => {
      textY += item.extraTop;
      const lineMidY = textY + item.lineH / 2;
      ctx.font = `${item.style.italic ? 'italic ' : ''}${item.style.bold ? '700 ' : '400 '}${item.fontPx}px ${kopFontCss}`;
      const align = item.style.align;
      const drawAlign: CanvasTextAlign =
        align === 'left' || align === 'justify' ? 'left' : align === 'right' ? 'right' : 'center';
      const anchorX =
        align === 'left' || align === 'justify'
          ? textLeftX
          : align === 'right'
          ? textRightX
          : textCenterX;

      drawTruncatedText(ctx, item.text, anchorX, lineMidY, textMaxW, drawAlign);

      if (item.style.underline) {
        const w = Math.min(textMaxW, ctx.measureText(item.text).width);
        let uStartX = textCenterX - w / 2;
        if (align === 'left' || align === 'justify') uStartX = textLeftX;
        else if (align === 'right') uStartX = textRightX - w;
        const uY = lineMidY + item.fontPx * 0.45;
        ctx.strokeStyle = '#000000';
        ctx.lineWidth = Math.max(1, item.fontPx * 0.06);
        ctx.beginPath();
        ctx.moveTo(uStartX, uY);
        ctx.lineTo(uStartX + w, uY);
        ctx.stroke();
      }

      textY += item.lineH;
    });

    const ruleY = y + kopContentH + Math.round(10 * pngUiScale);
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = 2.8;
    ctx.beginPath();
    ctx.moveTo(marginX, ruleY);
    ctx.lineTo(logicalW - marginX, ruleY);
    ctx.stroke();
    ctx.lineWidth = 1.2;
    ctx.beginPath();
    ctx.moveTo(marginX, ruleY + 4.5);
    ctx.lineTo(logicalW - marginX, ruleY + 4.5);
    ctx.stroke();

    y += headerBandH + 18;
  }

  // 2. Title & Identity Banner
  if (isFormal) {
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillStyle = '#000000';
    ctx.font = '800 28px "Plus Jakarta Sans", Arial, sans-serif';
    drawTruncatedText(ctx, targetTitle, logicalW / 2, y + 26, contentW, 'center');
    ctx.fillStyle = '#334155';
    ctx.font = '500 15px "Plus Jakarta Sans", Arial, sans-serif';
    const subText = [
      targetSubtitle,
      teacherNip ? `NIP. ${teacherNip}` : '',
      `TA ${session.academicYear} · Semester ${session.semester}`,
      `${model.totalJp} JP/Minggu`,
    ]
      .filter(Boolean)
      .join('   ·   ');
    drawTruncatedText(ctx, subText, logicalW / 2, y + 60, contentW, 'center');
  } else {
    const grad = ctx.createLinearGradient(marginX, y, logicalW - marginX, y + bannerH);
    grad.addColorStop(0, '#1e1b4b');
    grad.addColorStop(0.55, '#312e81');
    grad.addColorStop(1, '#3730a3');
    ctx.fillStyle = grad;
    drawRoundedRect(ctx, marginX, y, contentW, bannerH, 14);
    ctx.fill();

    // Left title block
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillStyle = '#c7d2fe';
    ctx.font = '700 12.5px "Plus Jakarta Sans", Arial, sans-serif';
    const eyebrow = `${settings.schoolName.toUpperCase()}  ·  JADWAL MENGAJAR MINGGUAN  ·  TA ${session.academicYear} (${session.semester.toUpperCase()})`;
    drawTruncatedText(ctx, eyebrow, marginX + 26, y + 26, contentW - 360, 'left');

    ctx.fillStyle = '#ffffff';
    ctx.font = '800 26px "Outfit", "Plus Jakarta Sans", Arial, sans-serif';
    drawTruncatedText(ctx, targetTitle, marginX + 26, y + 56, contentW - 380, 'left');

    if (targetSubtitle || teacherNip) {
      ctx.fillStyle = '#e0e7ff';
      ctx.font = '500 13px "Plus Jakarta Sans", Arial, sans-serif';
      const metaLine = [targetSubtitle, teacherNip ? `NIP. ${teacherNip}` : '']
        .filter(Boolean)
        .join('  ·  ');
      drawTruncatedText(ctx, metaLine, marginX + 26, y + 77, contentW - 380, 'left');
    }

    // Right metric summary box inside banner
    const statBoxW = 310;
    const statBoxX = logicalW - marginX - statBoxW - 18;
    ctx.fillStyle = 'rgba(255, 255, 255, 0.11)';
    drawRoundedRect(ctx, statBoxX, y + 14, statBoxW, bannerH - 28, 10);
    ctx.fill();
    ctx.strokeStyle = 'rgba(255, 255, 255, 0.18)';
    ctx.lineWidth = 1;
    ctx.stroke();

    const stats = [
      { label: 'Beban Jam', value: `${model.totalJp} JP` },
      { label: 'Pertemuan', value: `${model.totalSessions}x` },
      { label: 'Kelas', value: `${model.uniqueClasses.length}` },
    ];
    const colStatW = statBoxW / 3;
    stats.forEach((st, idx) => {
      const sx = statBoxX + idx * colStatW + colStatW / 2;
      ctx.textAlign = 'center';
      ctx.fillStyle = '#ffffff';
      ctx.font = '800 20px "JetBrains Mono", monospace';
      ctx.fillText(st.value, sx, y + 40);
      ctx.fillStyle = '#c7d2fe';
      ctx.font = '600 11px "Plus Jakarta Sans", Arial, sans-serif';
      ctx.fillText(st.label, sx, y + 62);
      if (idx > 0) {
        ctx.strokeStyle = 'rgba(255, 255, 255, 0.18)';
        ctx.beginPath();
        ctx.moveTo(statBoxX + idx * colStatW, y + 22);
        ctx.lineTo(statBoxX + idx * colStatW, y + bannerH - 22);
        ctx.stroke();
      }
    });
  }

  y += bannerH + 18;

  // 3. Weekly Timetable Grid
  const gridTop = y;
  ctx.save();
  if (!isFormal) {
    drawRoundedRect(ctx, marginX, gridTop, contentW, totalGridH, 12);
    ctx.clip();
  }

  // Table Head
  ctx.fillStyle = isFormal ? '#f1f5f9' : '#f1f5f9';
  ctx.fillRect(marginX, gridTop, contentW, tableHeadH);

  // Corner Header ("HARI / JAM")
  ctx.fillStyle = isFormal ? '#e2e8f0' : '#e2e8f0';
  ctx.fillRect(marginX, gridTop, dayColW, tableHeadH);
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#0f172a';
  ctx.font = '800 13px "Plus Jakarta Sans", Arial, sans-serif';
  ctx.fillText('HARI', marginX + dayColW / 2, gridTop + (showTimeSlots ? 23 : 22));
  if (showTimeSlots) {
    ctx.fillStyle = '#475569';
    ctx.font = '600 11px "Plus Jakarta Sans", Arial, sans-serif';
    ctx.fillText('Jam / Waktu', marginX + dayColW / 2, gridTop + 45);
  }

  // Period Header Columns
  model.periods.forEach((col, idx) => {
    const cx = marginX + dayColW + idx * periodW;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillStyle = '#0f172a';
    ctx.font = '800 19px "JetBrains Mono", monospace';
    ctx.fillText(String(col.period), cx + periodW / 2, gridTop + (showTimeSlots ? 23 : 22));
    if (showTimeSlots && col.timeRange) {
      ctx.fillStyle = '#475569';
      ctx.font = '600 10.5px "JetBrains Mono", monospace';
      drawTruncatedText(ctx, col.timeRange, cx + periodW / 2, gridTop + 47, periodW - 8, 'center');
    }
  });

  // Rows & Cells
  let curY = gridTop + tableHeadH;
  model.rows.forEach((row, rIdx) => {
    const rh = rowHeights[rIdx];
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(marginX, curY, contentW, rh);

    // Day Label Column
    ctx.fillStyle = isFormal ? '#f8fafc' : '#f8fafc';
    ctx.fillRect(marginX, curY, dayColW, rh);

    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    if (!isFormal) {
      // Crisp small monogram circle above day name
      ctx.fillStyle = '#e0e7ff';
      drawRoundedRect(ctx, marginX + dayColW / 2 - 18, curY + rh / 2 - 26, 36, 22, 6);
      ctx.fill();
      ctx.fillStyle = '#3730a3';
      ctx.font = '800 11px "JetBrains Mono", monospace';
      ctx.fillText(row.shortCode, marginX + dayColW / 2, curY + rh / 2 - 15);

      ctx.fillStyle = '#0f172a';
      ctx.font = '700 17px "Outfit", "Plus Jakarta Sans", Arial, sans-serif';
      ctx.fillText(row.day, marginX + dayColW / 2, curY + rh / 2 + 12);

      if (row.totalJp > 0) {
        ctx.fillStyle = '#64748b';
        ctx.font = '600 10.5px "Plus Jakarta Sans", Arial, sans-serif';
        ctx.fillText(`${row.totalJp} JP`, marginX + dayColW / 2, curY + rh - 14);
      }
    } else {
      ctx.fillStyle = '#000000';
      ctx.font = '700 20px "Plus Jakarta Sans", Arial, sans-serif';
      ctx.fillText(row.day, marginX + dayColW / 2, curY + rh / 2);
    }

    // Period Cells (merged when colSpan > 1)
    row.cells.forEach((cell) => {
      const cellX = marginX + dayColW + (cell.startPeriod - 1) * periodW;
      const cellW = cell.colSpan * periodW;

      if (cell.blocks.length === 0) {
        // Subtle dot or empty grid cell
        if (!isFormal) {
          ctx.fillStyle = '#fafbfc';
          ctx.fillRect(cellX, curY, cellW, rh);
        }
      } else {
        const innerPad = isFormal ? 4 : 6;
        const gapY = 5;
        const blockCount = cell.blocks.length;
        const availH = rh - innerPad * 2 - gapY * (blockCount - 1);
        const eachH = availH / blockCount;

        cell.blocks.forEach((block, bIdx) => {
          const pal = isFormal ? FORMAL_BW_PALETTE : block.palette;
          const bx = cellX + innerPad;
          const by = curY + innerPad + bIdx * (eachH + gapY);
          const bw = cellW - innerPad * 2;
          const bh = eachH;

          // Block surface
          ctx.fillStyle = pal.bg;
          if (isFormal) {
            ctx.fillRect(bx, by, bw, bh);
          } else {
            drawRoundedRect(ctx, bx, by, bw, bh, 8);
            ctx.fill();
            ctx.strokeStyle = pal.border;
            ctx.lineWidth = 1.2;
            ctx.stroke();

            // Crisp top accent bar
            ctx.save();
            drawRoundedRect(ctx, bx, by, bw, bh, 8);
            ctx.clip();
            ctx.fillStyle = pal.topBar;
            ctx.fillRect(bx, by, bw, 4);
            ctx.restore();
          }

          // Top-left corner: Subject code (or class in Class mode)
          const cornerLeft = getBlockCornerLeft(block, groupMode);
          const cornerRight = getBlockCornerRight(block);
          const primaryText = getBlockPrimaryText(block, groupMode);
          const secondaryText = getBlockSecondaryText(block, groupMode);

          ctx.textBaseline = 'top';
          ctx.fillStyle = isFormal ? '#0f172a' : pal.badgeText;
          ctx.font = '700 11px "JetBrains Mono", monospace';
          drawTruncatedText(ctx, cornerLeft, bx + 9, by + 9, bw * 0.56, 'left');

          if (cornerRight && bw > 110) {
            ctx.fillStyle = isFormal ? '#475569' : pal.subColor;
            ctx.font = '600 10.5px "Plus Jakarta Sans", Arial, sans-serif';
            drawTruncatedText(ctx, cornerRight, bx + bw - 9, by + 9, bw * 0.4, 'right');
          }

          // Center Primary Label (Class or Subject)
          ctx.textBaseline = 'middle';
          ctx.fillStyle = pal.titleColor;
          const titleFontPx =
            blockCount > 1
              ? 15
              : bw < 140
              ? 16
              : primaryText.length > 14
              ? 18
              : 22;
          ctx.font = `800 ${titleFontPx}px "Outfit", "Plus Jakarta Sans", Arial, sans-serif`;
          const centerY = by + bh * (blockCount > 1 ? 0.56 : 0.52);
          drawTruncatedText(ctx, primaryText, bx + bw / 2, centerY, bw - 16, 'center');

          // Secondary bottom subtitle (Subject / Teacher)
          if (bh >= 72) {
            ctx.textBaseline = 'bottom';
            ctx.fillStyle = isFormal ? '#334155' : pal.subColor;
            ctx.font = '600 11px "Plus Jakarta Sans", Arial, sans-serif';
            drawTruncatedText(ctx, secondaryText, bx + bw / 2, by + bh - 8, bw - 16, 'center');
          }
        });
      }

      // Draw right cell boundary
      ctx.strokeStyle = isFormal ? '#1e293b' : '#cbd5e1';
      ctx.lineWidth = isFormal ? 1.2 : 1;
      ctx.beginPath();
      ctx.moveTo(cellX + cellW, curY);
      ctx.lineTo(cellX + cellW, curY + rh);
      ctx.stroke();
    });

    // Horizontal row border
    ctx.strokeStyle = isFormal ? '#0f172a' : '#cbd5e1';
    ctx.lineWidth = isFormal ? 1.5 : 1.2;
    ctx.beginPath();
    ctx.moveTo(marginX, curY);
    ctx.lineTo(marginX + contentW, curY);
    ctx.stroke();

    curY += rh;
  });

  // Vertical header lines & Day column right border
  ctx.strokeStyle = isFormal ? '#0f172a' : '#cbd5e1';
  ctx.lineWidth = isFormal ? 1.5 : 1.2;
  ctx.beginPath();
  ctx.moveTo(marginX + dayColW, gridTop);
  ctx.lineTo(marginX + dayColW, gridTop + totalGridH);
  ctx.stroke();

  model.periods.forEach((_, idx) => {
    if (idx === 0) return;
    const x = marginX + dayColW + idx * periodW;
    ctx.strokeStyle = isFormal ? '#475569' : '#cbd5e1';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(x, gridTop);
    ctx.lineTo(x, gridTop + tableHeadH);
    ctx.stroke();
  });

  ctx.restore();

  // Outer Grid Border
  ctx.strokeStyle = isFormal ? '#0f172a' : '#94a3b8';
  ctx.lineWidth = isFormal ? 2 : 1.5;
  if (isFormal) {
    ctx.strokeRect(marginX, gridTop, contentW, totalGridH);
  } else {
    drawRoundedRect(ctx, marginX, gridTop, contentW, totalGridH, 12);
    ctx.stroke();
  }

  let postGridY = gridTop + totalGridH + 14;

  if (showTimeSlots && model.timetableNotesLine) {
    ctx.fillStyle = '#475569';
    ctx.font = '500 11.5px "Plus Jakarta Sans", Arial, sans-serif';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    drawTruncatedText(ctx, model.timetableNotesLine, marginX + 6, postGridY + 8, contentW - 12, 'left');
    postGridY += 26;
  }

  // 4. Subject Legend Strip (in Modern theme)
  if (!isFormal && model.uniqueSubjects.length > 0) {
    ctx.fillStyle = '#f8fafc';
    drawRoundedRect(ctx, marginX, postGridY, contentW, legendH, 10);
    ctx.fill();
    ctx.strokeStyle = '#e2e8f0';
    ctx.lineWidth = 1;
    ctx.stroke();

    let lx = marginX + 18;
    const ly = postGridY + legendH / 2;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'left';
    ctx.fillStyle = '#475569';
    ctx.font = '700 12px "Plus Jakarta Sans", Arial, sans-serif';
    ctx.fillText('Keterangan Mapel:', lx, ly);
    lx += 135;

    for (const subj of model.uniqueSubjects) {
      const idx = model.subjectColorIndex.get(subj.toLowerCase()) ?? 0;
      const pal = model.subjectColorIndex
        ? getPaletteByIndex(idx)
        : FORMAL_BW_PALETTE;
      const code = getSubjectCodeShort(subj);
      const label = `${code} = ${subj}`;
      ctx.font = '600 12px "Plus Jakarta Sans", Arial, sans-serif';
      const tw = ctx.measureText(label).width;
      if (lx + tw + 36 > logicalW - marginX - 16) break;

      ctx.fillStyle = pal.topBar;
      drawRoundedRect(ctx, lx, ly - 6, 12, 12, 3);
      ctx.fill();
      ctx.fillStyle = '#1e293b';
      ctx.fillText(label, lx + 18, ly);
      lx += tw + 38;
    }

    postGridY += legendH + 14;
  }

  // 5. Optional Official Signature Block (synced 1:1 with custom drag & 8-direction resize)
  if (showSignature) {
    const alignCenter = sigPos.preset === 'tengah';
    const drawCanvasSig = (
      x: number,
      topY: number,
      blockWidthPx: number,
      topLbl: string,
      roleLbl: string,
      personName: string,
      personNip: string,
      sigImg: HTMLImageElement | null,
      withStamp: boolean,
      sigSizePx: number,
      sigWidthPx: number | undefined,
      sigOffX: number,
      sigOffY: number
    ) => {
      const s = pngUiScale;
      const boxW = blockWidthPx * s;
      const textAnchorX = alignCenter ? x + boxW / 2 : x;
      ctx.textAlign = alignCenter ? 'center' : 'left';
      ctx.textBaseline = 'top';
      ctx.fillStyle = '#0f172a';
      ctx.font = `500 ${Math.round(12.5 * s)}px "Plus Jakarta Sans", Arial, sans-serif`;
      ctx.fillText(topLbl, textAnchorX, topY);
      ctx.fillText(roleLbl, textAnchorX, topY + Math.round(16 * s));

      const mediaTop = topY + Math.round(34 * s);
      const mediaH = 72 * s;

      if (withStamp && stampImg && stampInfo) {
        const isStretched = sigGeo.stampWidthPx !== sigGeo.stampSizePx;
        const stampLeftLocal =
          (alignCenter ? blockWidthPx / 2 - 23 : 18) -
          sigGeo.stampWidthPx / 2 +
          sigGeo.stampOffsetX;
        const stampTopLocal = (72 - sigGeo.stampSizePx) / 2 + sigGeo.stampOffsetY;
        let dw = sigGeo.stampWidthPx * s;
        let dh = sigGeo.stampSizePx * s;
        if (!isStretched) {
          const d = fitContainDimensions(stampInfo.width, stampInfo.height, dw, dh);
          dw = d.width;
          dh = d.height;
        }
        ctx.save();
        ctx.globalAlpha = 0.85;
        ctx.drawImage(
          stampImg,
          x + stampLeftLocal * s,
          mediaTop + stampTopLocal * s,
          dw,
          dh
        );
        ctx.restore();
      }

      if (sigImg) {
        const isSigStretched = Boolean(sigWidthPx && sigWidthPx > 0);
        let sw = (sigWidthPx || Math.round(sigSizePx * 2.85)) * s;
        let sh = sigSizePx * s;
        if (!isSigStretched) {
          const d = fitContainDimensions(
            sigImg.naturalWidth || 120,
            sigImg.naturalHeight || 60,
            sw,
            sh
          );
          sw = d.width;
          sh = d.height;
        }
        const drawX = alignCenter
          ? x + (boxW - sw) / 2 + sigOffX * s
          : x + sigOffX * s;
        const drawY = mediaTop + (mediaH - sh) / 2 + sigOffY * s;
        ctx.drawImage(sigImg, drawX, drawY, sw, sh);
      }

      const nameY = mediaTop + mediaH + Math.round(6 * s);
      ctx.font = `700 ${Math.round(13 * s)}px "Plus Jakarta Sans", Arial, sans-serif`;
      ctx.fillStyle = '#0f172a';
      ctx.fillText(personName, textAnchorX, nameY);
      const nw = ctx.measureText(personName).width;
      const lineStartX = alignCenter ? textAnchorX - nw / 2 : textAnchorX;
      ctx.strokeStyle = '#0f172a';
      ctx.lineWidth = 1.2;
      ctx.beginPath();
      ctx.moveTo(lineStartX, nameY + Math.round(16 * s));
      ctx.lineTo(lineStartX + nw, nameY + Math.round(16 * s));
      ctx.stroke();

      ctx.font = `500 ${Math.round(12 * s)}px "Plus Jakarta Sans", Arial, sans-serif`;
      ctx.fillStyle = '#334155';
      ctx.fillText(`NIP. ${personNip || '-'}`, textAnchorX, nameY + Math.round(21 * s));
    };

    const s = pngUiScale;
    let kepsekX = marginX + 24;
    let kepsekY = postGridY;
    let guruX = marginX + contentW * 0.62;
    let guruY = postGridY;

    if (sigPos.preset === 'kanan-kiri') {
      kepsekX = marginX + contentW * 0.62;
      guruX = marginX + 24;
    } else if (sigPos.preset === 'tengah') {
      kepsekX = logicalW / 2 - sigGeo.kepsekBlockWidthPx * s - 28;
      guruX = logicalW / 2 + 28;
    } else if (sigPos.preset === 'kiri') {
      kepsekX = marginX + 24;
      guruX = marginX + 24;
      guruY = postGridY + 150 * s;
    } else if (sigPos.preset === 'kanan') {
      kepsekX = logicalW - marginX - sigGeo.kepsekBlockWidthPx * s - 24;
      guruX = logicalW - marginX - sigGeo.guruBlockWidthPx * s - 24;
      guruY = postGridY + 150 * s;
    } else if (sigPos.preset === 'bebas') {
      kepsekX = Math.min(
        logicalW - marginX - 180,
        marginX + (contentW * sigPos.principalX) / 100
      );
      kepsekY = postGridY + sigPos.principalY * s;
      guruX = Math.min(
        logicalW - marginX - 180,
        marginX + (contentW * sigPos.teacherX) / 100
      );
      guruY = postGridY + sigPos.teacherY * s;
    }

    drawCanvasSig(
      kepsekX,
      kepsekY,
      sigGeo.kepsekBlockWidthPx,
      'Mengetahui,',
      settings.principalTitle,
      settings.principalName,
      settings.principalNip,
      kepsekSigImg,
      sigGeo.stampOnKepsek,
      sigGeo.kepsekSigSizePx,
      sigGeo.kepsekSigWidthPx,
      sigGeo.kepsekSigOffsetX,
      sigGeo.kepsekSigOffsetY
    );
    drawCanvasSig(
      guruX,
      guruY,
      sigGeo.guruBlockWidthPx,
      `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
      signer.roleLabel,
      signer.name,
      signer.nip,
      guruSigImg,
      sigGeo.stampOnGuru,
      sigGeo.guruSigSizePx,
      sigGeo.guruSigWidthPx,
      sigGeo.guruSigOffsetX,
      sigGeo.guruSigOffsetY
    );
    postGridY += sigH + 10;
  }

  // 6. Clean Footer
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#64748b';
  ctx.font = '500 12px "Plus Jakarta Sans", Arial, sans-serif';
  ctx.textAlign = 'left';
  ctx.fillText(
    `Dicetak pada: ${formatLongDateId(getTodayISO())}  ·  ${settings.schoolName}`,
    marginX,
    logicalH - bottomPad - 12
  );
  ctx.textAlign = 'right';
  ctx.fillText(
    `TA ${session.academicYear} · Semester ${session.semester}`,
    logicalW - marginX,
    logicalH - bottomPad - 12
  );

  const pngUrl = canvas.toDataURL('image/png');
  const a = document.createElement('a');
  a.href = pngUrl;
  a.download = `${filenameBase}.png`;
  a.click();
}

function getPaletteByIndex(idx: number) {
  const palettes = [
    { topBar: '#4f46e5' },
    { topBar: '#059669' },
    { topBar: '#0284c7' },
    { topBar: '#d97706' },
    { topBar: '#7c3aed' },
    { topBar: '#e11d48' },
    { topBar: '#0d9488' },
    { topBar: '#c026d3' },
  ];
  return palettes[idx % palettes.length];
}

function getSubjectCodeShort(subject: string): string {
  const clean = (subject || '').trim();
  if (!clean) return 'MPL';
  const words = clean
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .split(/\s+/)
    .filter(Boolean);
  if (words.length === 1) return words[0].slice(0, 4).toUpperCase();
  if (words.length === 2) {
    if (words[0].length >= 2) return `${words[0].slice(0, 1)}${words[1].slice(0, 2)}`.toUpperCase();
    return words.map((w) => w[0]).join('').toUpperCase();
  }
  return words.slice(0, 4).map((w) => w[0]).join('').toUpperCase();
}

// ---------------------------------------------------------------------------
// 2. Vector PDF Exporter (Single or Multi-Page Booklet)
// ---------------------------------------------------------------------------
function renderMatrixPageToPdf(params: {
  doc: jsPDF;
  db: PortalDatabase;
  model: ScheduleMatrixModel;
  groupMode: MatrixGroupMode;
  targetTitle: string;
  targetSubtitle?: string;
  teacherNip?: string;
  visualTheme: MatrixVisualTheme;
  showKop: boolean;
  showTimeSlots: boolean;
  showSignature: boolean;
  pdfFont: 'times' | 'helvetica';
  leftLogoInfo: PngImageInfo | null;
  rightLogoInfo: PngImageInfo | null;
  kepsekSigInfo: PngImageInfo | null;
  guruSigInfo: PngImageInfo | null;
  stampInfo: PngImageInfo | null;
  signerName: string;
  signerNip: string;
  signerRoleLabel: string;
  signaturePosition?: SignaturePositionSettings;
}) {
  const {
    doc,
    db,
    model,
    groupMode,
    targetTitle,
    targetSubtitle = '',
    teacherNip = '',
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    pdfFont,
    leftLogoInfo,
    rightLogoInfo,
    kepsekSigInfo,
    guruSigInfo,
    stampInfo,
    signerName,
    signerNip,
    signerRoleLabel,
    signaturePosition,
  } = params;

  const { settings, session } = db;
  const sigPos: SignaturePositionSettings = signaturePosition ?? settings.signaturePosition;
  const sigGeo = resolveMatrixSigGeometry(sigPos);
  const isFormal = visualTheme === 'formal';
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 11;
  const contentW = pageWidth - marginX * 2;
  let cursorY = 10;

  if (showKop) {
    cursorY = drawPdfKopSurat({
      doc,
      kop: settings.kopSurat,
      leftLogoPng: leftLogoInfo,
      rightLogoPng: rightLogoInfo,
      marginX,
      startY: cursorY,
      fallbackFont: pdfFont,
    }) - 3;
  }

  // Banner / Title Header
  if (isFormal) {
    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(13.5);
    doc.setTextColor(0, 0, 0);
    doc.text(targetTitle, pageWidth / 2, cursorY + 3, { align: 'center' });
    doc.setFont(pdfFont, 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(51, 65, 85);
    const metaStr = [
      targetSubtitle,
      teacherNip ? `NIP. ${teacherNip}` : '',
      `TA ${session.academicYear} · Semester ${session.semester}`,
      `${model.totalJp} JP/Minggu`,
    ]
      .filter(Boolean)
      .join('  ·  ');
    doc.text(metaStr, pageWidth / 2, cursorY + 8, { align: 'center' });
    cursorY += 12.5;
  } else {
    const bannerH = 16;
    doc.setFillColor(30, 27, 75);
    doc.roundedRect(marginX, cursorY, contentW, bannerH, 2.5, 2.5, 'F');

    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(199, 210, 254);
    doc.text(
      `${settings.schoolName.toUpperCase()} · JADWAL MENGAJAR MINGGUAN · TA ${session.academicYear} (${session.semester.toUpperCase()})`,
      marginX + 4.5,
      cursorY + 4.5
    );

    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(12);
    doc.setTextColor(255, 255, 255);
    doc.text(targetTitle, marginX + 4.5, cursorY + 10.2, { maxWidth: contentW - 65 });

    if (targetSubtitle || teacherNip) {
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(7.2);
      doc.setTextColor(224, 231, 255);
      const subStr = [targetSubtitle, teacherNip ? `NIP. ${teacherNip}` : '']
        .filter(Boolean)
        .join(' · ');
      doc.text(subStr, marginX + 4.5, cursorY + 14.2, { maxWidth: contentW - 65 });
    }

    // Right stats pill area
    const boxW = 54;
    const boxX = marginX + contentW - boxW - 3;
    doc.setFillColor(49, 46, 129);
    doc.roundedRect(boxX, cursorY + 2.5, boxW, bannerH - 5, 1.8, 1.8, 'F');
    const statItems = [
      { lbl: 'Jam', val: `${model.totalJp} JP` },
      { lbl: 'Sesi', val: `${model.totalSessions}x` },
      { lbl: 'Kelas', val: `${model.uniqueClasses.length}` },
    ];
    statItems.forEach((st, idx) => {
      const sx = boxX + (idx + 0.5) * (boxW / 3);
      doc.setFont(pdfFont, 'bold');
      doc.setFontSize(8.8);
      doc.setTextColor(255, 255, 255);
      doc.text(st.val, sx, cursorY + 7.4, { align: 'center' });
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(6.2);
      doc.setTextColor(199, 210, 254);
      doc.text(st.lbl, sx, cursorY + 11.4, { align: 'center' });
    });

    cursorY += bannerH + 3.5;
  }

  // Reserve bottom space for footer & optional signature
  const PX_TO_MM = 0.264583;
  const footerReserve = 7;
  const notesReserve = showTimeSlots && model.timetableNotesLine ? 5 : 0;
  const tallestMediaMm =
    Math.max(72, sigGeo.kepsekSigSizePx, sigGeo.guruSigSizePx, sigGeo.stampSizePx) * PX_TO_MM;
  const sigBlockNeedMm = Math.max(36, 18 + tallestMediaMm);
  const sigReserve = showSignature
    ? Math.min(82, sigBlockNeedMm + (sigPos.preset === 'kiri' || sigPos.preset === 'kanan' ? 28 : 0))
    : 0;
  const legendReserve = !isFormal && model.uniqueSubjects.length > 0 ? 8 : 0;
  const maxGridH = Math.max(
    55,
    pageHeight - cursorY - footerReserve - notesReserve - sigReserve - legendReserve - 4
  );

  const dayColW = 24;
  const periodW = (contentW - dayColW) / model.periods.length;
  const headH = showTimeSlots ? 11.5 : 8;
  const rowCount = model.rows.length;
  const rawRowH = (maxGridH - headH) / rowCount;
  const rowH = Math.min(26, Math.max(12, rawRowH));
  const gridH = headH + rowH * rowCount;

  // Grid Header Row
  doc.setFillColor(241, 245, 249);
  doc.rect(marginX, cursorY, contentW, headH, 'F');
  doc.setFillColor(226, 232, 240);
  doc.rect(marginX, cursorY, dayColW, headH, 'F');

  doc.setFont(pdfFont, 'bold');
  doc.setFontSize(8);
  doc.setTextColor(15, 23, 42);
  doc.text('HARI', marginX + dayColW / 2, cursorY + (showTimeSlots ? 4.8 : 5.2), {
    align: 'center',
  });
  if (showTimeSlots) {
    doc.setFont(pdfFont, 'normal');
    doc.setFontSize(6);
    doc.setTextColor(71, 85, 105);
    doc.text('Jam / Waktu', marginX + dayColW / 2, cursorY + 8.8, { align: 'center' });
  }

  model.periods.forEach((col, idx) => {
    const cx = marginX + dayColW + idx * periodW;
    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(15, 23, 42);
    doc.text(String(col.period), cx + periodW / 2, cursorY + (showTimeSlots ? 5 : 5.3), {
      align: 'center',
    });
    if (showTimeSlots && col.timeRange) {
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(5.5);
      doc.setTextColor(71, 85, 105);
      doc.text(col.timeRange, cx + periodW / 2, cursorY + 9, {
        align: 'center',
        maxWidth: periodW - 1.5,
      });
    }
    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.2);
    doc.line(cx, cursorY, cx, cursorY + headH);
  });

  // Rows
  let ry = cursorY + headH;
  model.rows.forEach((row) => {
    doc.setFillColor(248, 250, 252);
    doc.rect(marginX, ry, dayColW, rowH, 'F');

    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(15, 23, 42);
    doc.text(row.day, marginX + dayColW / 2, ry + rowH / 2 - (row.totalJp > 0 ? 1 : 0), {
      align: 'center',
    });
    if (!isFormal && row.totalJp > 0) {
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(6.2);
      doc.setTextColor(100, 116, 139);
      doc.text(`${row.totalJp} JP`, marginX + dayColW / 2, ry + rowH / 2 + 4.2, {
        align: 'center',
      });
    }

    row.cells.forEach((cell) => {
      const cellX = marginX + dayColW + (cell.startPeriod - 1) * periodW;
      const cellW = cell.colSpan * periodW;

      if (cell.blocks.length > 0) {
        const pad = isFormal ? 0.8 : 1.1;
        const count = cell.blocks.length;
        const gap = 0.8;
        const eachH = (rowH - pad * 2 - gap * (count - 1)) / count;

        cell.blocks.forEach((block, bIdx) => {
          const pal = isFormal ? FORMAL_BW_PALETTE : block.palette;
          const bx = cellX + pad;
          const by = ry + pad + bIdx * (eachH + gap);
          const bw = cellW - pad * 2;

          doc.setFillColor(...pal.pdfFill);
          if (isFormal) {
            doc.rect(bx, by, bw, eachH, 'F');
          } else {
            doc.roundedRect(bx, by, bw, eachH, 1.2, 1.2, 'F');
            doc.setFillColor(...pal.pdfAccent);
            doc.rect(bx, by, bw, 0.9, 'F');
          }

          const cornerLeft = getBlockCornerLeft(block, groupMode);
          const cornerRight = getBlockCornerRight(block);
          const primary = getBlockPrimaryText(block, groupMode);
          const secondary = getBlockSecondaryText(block, groupMode);

          doc.setFont(pdfFont, 'bold');
          doc.setFontSize(count > 1 ? 5.2 : 6);
          doc.setTextColor(...pal.pdfText);
          doc.text(cornerLeft, bx + 1.4, by + 3, { maxWidth: bw * 0.55 });

          if (cornerRight && bw > 22) {
            doc.setFont(pdfFont, 'normal');
            doc.setFontSize(5.4);
            doc.setTextColor(71, 85, 105);
            doc.text(cornerRight, bx + bw - 1.4, by + 3, {
              align: 'right',
              maxWidth: bw * 0.42,
            });
          }

          doc.setFont(pdfFont, 'bold');
          doc.setFontSize(count > 1 ? 7.5 : primary.length > 14 ? 8.5 : 10);
          doc.setTextColor(...pal.pdfText);
          doc.text(primary, bx + bw / 2, by + eachH * 0.57, {
            align: 'center',
            maxWidth: bw - 2.5,
          });

          if (eachH >= 13) {
            doc.setFont(pdfFont, 'normal');
            doc.setFontSize(5.8);
            doc.setTextColor(51, 65, 85);
            doc.text(secondary, bx + bw / 2, by + eachH - 1.6, {
              align: 'center',
              maxWidth: bw - 2.5,
            });
          }
        });
      }

      doc.setDrawColor(isFormal ? 30 : 203, isFormal ? 41 : 213, isFormal ? 59 : 225);
      doc.setLineWidth(0.2);
      doc.line(cellX + cellW, ry, cellX + cellW, ry + rowH);
    });

    doc.setDrawColor(isFormal ? 15 : 148, isFormal ? 23 : 163, isFormal ? 42 : 184);
    doc.setLineWidth(isFormal ? 0.3 : 0.25);
    doc.line(marginX, ry, marginX + contentW, ry);

    ry += rowH;
  });

  // Outer frame + day divider
  doc.setDrawColor(isFormal ? 15 : 100, isFormal ? 23 : 116, isFormal ? 42 : 139);
  doc.setLineWidth(0.4);
  doc.rect(marginX, cursorY, contentW, gridH, 'S');
  doc.line(marginX + dayColW, cursorY, marginX + dayColW, cursorY + gridH);

  let afterGridY = cursorY + gridH + 3.5;

  if (showTimeSlots && model.timetableNotesLine) {
    doc.setFont(pdfFont, 'normal');
    doc.setFontSize(6.5);
    doc.setTextColor(71, 85, 105);
    doc.text(model.timetableNotesLine, marginX + 1, afterGridY + 2.5, { maxWidth: contentW - 2 });
    afterGridY += 5;
  }

  // Legend Strip
  if (!isFormal && model.uniqueSubjects.length > 0) {
    doc.setFillColor(248, 250, 252);
    doc.roundedRect(marginX, afterGridY, contentW, 6.5, 1.2, 1.2, 'F');
    doc.setDrawColor(226, 232, 240);
    doc.setLineWidth(0.2);
    doc.roundedRect(marginX, afterGridY, contentW, 6.5, 1.2, 1.2, 'S');

    let lx = marginX + 3;
    doc.setFont(pdfFont, 'bold');
    doc.setFontSize(6.5);
    doc.setTextColor(71, 85, 105);
    doc.text('Keterangan:', lx, afterGridY + 4.3);
    lx += 18;

    for (const subj of model.uniqueSubjects) {
      const pal = model.subjectColorIndex
        ? getSubjectAccentPaletteForPdf(subj, model.subjectColorIndex)
        : [15, 23, 42] as [number, number, number];
      const lbl = `${getSubjectCodeShort(subj)} = ${subj}`;
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(6.5);
      const w = doc.getTextWidth(lbl);
      if (lx + w + 8 > marginX + contentW - 3) break;
      doc.setFillColor(...pal);
      doc.rect(lx, afterGridY + 2.1, 2.2, 2.2, 'F');
      doc.setTextColor(30, 41, 59);
      doc.text(lbl, lx + 3.2, afterGridY + 4.3);
      lx += w + 8;
    }
    afterGridY += 9;
  }

  // Signature Block (synced 1:1 with custom drag & 8-direction resize)
  if (showSignature) {
    const drawSig = (
      xMm: number,
      yMm: number,
      topLbl: string,
      roleTitle: string,
      pName: string,
      pNip: string,
      sInfo: PngImageInfo | null,
      withStamp: boolean,
      sigSizePx: number,
      sigWidthPx: number | undefined,
      offX: number,
      offY: number
    ) => {
      const clampedY = Math.min(pageHeight - 28, Math.max(afterGridY + 1, yMm));
      doc.setFont(pdfFont, 'normal');
      doc.setFontSize(8.5);
      doc.setTextColor(15, 23, 42);
      doc.text(topLbl, xMm, clampedY);
      doc.text(roleTitle, xMm, clampedY + 4);

      const mediaTopMm = clampedY + 5.2;
      const boxHMm = 19;

      if (withStamp && stampInfo) {
        const stampWMm = sigGeo.stampWidthPx * PX_TO_MM;
        const stampHMm = sigGeo.stampSizePx * PX_TO_MM;
        const isStampStretched = sigGeo.stampWidthPx !== sigGeo.stampSizePx;
        const fitted = isStampStretched
          ? { width: stampWMm, height: stampHMm }
          : fitContainDimensions(stampInfo.width, stampInfo.height, stampWMm, stampHMm);
        const stampBaseX = (18 - sigGeo.stampWidthPx / 2 + sigGeo.stampOffsetX) * PX_TO_MM;
        const stampBaseY = ((72 - sigGeo.stampSizePx) / 2 + sigGeo.stampOffsetY) * PX_TO_MM;
        doc.addImage(
          stampInfo.dataUrl,
          'PNG',
          Math.max(marginX, xMm + stampBaseX),
          mediaTopMm + stampBaseY,
          fitted.width,
          fitted.height
        );
      }

      if (sInfo) {
        const sigHMm = sigSizePx * PX_TO_MM;
        const isSigStretched = Boolean(sigWidthPx && sigWidthPx > 0);
        const maxSigWMm = (sigWidthPx ?? Math.round(sigSizePx * 2.85)) * PX_TO_MM;
        const fitted = isSigStretched
          ? { width: maxSigWMm, height: sigHMm }
          : fitContainDimensions(sInfo.width, sInfo.height, maxSigWMm, sigHMm);
        const sigX = Math.max(marginX, xMm + offX * PX_TO_MM);
        const sigYPos = mediaTopMm + (boxHMm - fitted.height) / 2 + offY * PX_TO_MM;
        doc.addImage(sInfo.dataUrl, 'PNG', sigX, sigYPos, fitted.width, fitted.height);
      }

      const nameOffsetMm = 5.2 + Math.max(boxHMm, sigSizePx * PX_TO_MM * 0.9) + 1.5;
      const nameY = Math.min(pageHeight - 13, clampedY + nameOffsetMm);
      doc.setFont(pdfFont, 'bold');
      doc.text(pName, xMm, nameY);
      const nw = doc.getTextWidth(pName);
      doc.setLineWidth(0.25);
      doc.line(xMm, nameY + 0.8, xMm + nw, nameY + 0.8);
      doc.setFont(pdfFont, 'normal');
      doc.text(`NIP. ${pNip || '-'}`, xMm, nameY + 4.2);
    };

    const baseSigY = Math.min(afterGridY + 1, pageHeight - 34);
    const maxSigX = pageWidth - marginX - 48;
    let kepsekX = marginX + 6;
    let kepsekY = baseSigY;
    let guruX = pageWidth - marginX - 65;
    let guruY = baseSigY;

    if (sigPos.preset === 'kanan-kiri') {
      kepsekX = pageWidth - marginX - 65;
      guruX = marginX + 6;
    } else if (sigPos.preset === 'kiri') {
      kepsekX = marginX + 6;
      guruX = marginX + 6;
      guruY = baseSigY + 30;
    } else if (sigPos.preset === 'tengah') {
      kepsekX = pageWidth / 2 - 58;
      guruX = pageWidth / 2 + 12;
    } else if (sigPos.preset === 'kanan') {
      kepsekX = pageWidth - marginX - 65;
      guruX = pageWidth - marginX - 65;
      guruY = baseSigY + 30;
    } else if (sigPos.preset === 'bebas') {
      kepsekX = Math.min(maxSigX, marginX + (contentW * sigPos.principalX) / 100);
      kepsekY = baseSigY + sigPos.principalY * PX_TO_MM;
      guruX = Math.min(maxSigX, marginX + (contentW * sigPos.teacherX) / 100);
      guruY = baseSigY + sigPos.teacherY * PX_TO_MM;
    }

    drawSig(
      kepsekX,
      kepsekY,
      'Mengetahui,',
      settings.principalTitle,
      settings.principalName,
      settings.principalNip,
      kepsekSigInfo,
      sigGeo.stampOnKepsek,
      sigGeo.kepsekSigSizePx,
      sigGeo.kepsekSigWidthPx,
      sigGeo.kepsekSigOffsetX,
      sigGeo.kepsekSigOffsetY
    );
    drawSig(
      guruX,
      guruY,
      `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
      signerRoleLabel,
      signerName,
      signerNip,
      guruSigInfo,
      sigGeo.stampOnGuru,
      sigGeo.guruSigSizePx,
      sigGeo.guruSigWidthPx,
      sigGeo.guruSigOffsetX,
      sigGeo.guruSigOffsetY
    );
  }

  // Footer
  doc.setFont(pdfFont, 'normal');
  doc.setFontSize(7);
  doc.setTextColor(100, 116, 139);
  doc.text(
    `Dicetak: ${formatLongDateId(getTodayISO())} · ${settings.schoolName}`,
    marginX,
    pageHeight - 5
  );
  doc.text(
    `TA ${session.academicYear} · Semester ${session.semester}`,
    pageWidth - marginX,
    pageHeight - 5,
    { align: 'right' }
  );
}

function getSubjectAccentPaletteForPdf(
  subject: string,
  map: Map<string, number>
): [number, number, number] {
  const idx = map.get(subject.trim().toLowerCase()) ?? 0;
  const arr: [number, number, number][] = [
    [79, 70, 229],
    [5, 150, 105],
    [2, 132, 199],
    [217, 119, 6],
    [124, 58, 237],
    [225, 29, 72],
    [13, 148, 136],
    [192, 38, 211],
  ];
  return arr[idx % arr.length];
}

export async function exportScheduleMatrixToPdf(options: ScheduleMatrixExportOptions) {
  const {
    db,
    schedules,
    groupMode,
    targetTitle,
    targetSubtitle,
    teacherNip,
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    paperSize,
    fontFamily = 'Plus Jakarta Sans' as unknown as PrintFontFamily,
    filenameBase,
    overrideAccountId,
  } = options;

  const paperCfg = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;
  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: paperCfg.jsPdfFormat,
  });
  const pdfFont = mapPrintFontToPdf(fontFamily);
  doc.setFont(pdfFont, 'normal');

  const signer = resolveActiveSigner(db, overrideAccountId);
  const sigPos = options.signaturePosition ?? db.settings.signaturePosition;
  const showSigImage = db.settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, guruSigInfo, stampInfo] =
    await Promise.all([
      showKop ? imageUrlToPngWithMeta(db.settings.kopSurat.logoLeft) : Promise.resolve(null),
      showKop ? imageUrlToPngWithMeta(db.settings.kopSurat.logoRight) : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(db.settings.principalSignatureImage)
        : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(signer.signatureImage)
        : Promise.resolve(null),
      showSignature && sigPos.showStamp
        ? imageUrlToPngWithMeta(principalStampImage)
        : Promise.resolve(null),
    ]);

  const model = buildScheduleMatrixModel({
    schedules,
    effectiveDayMode: db.settings.effectiveDayMode,
    minPeriodCount: 10,
    lessonPeriodSlots: db.settings.lessonPeriodSlots,
    lessonBreakSlots: db.settings.lessonBreakSlots,
  });

  renderMatrixPageToPdf({
    doc,
    db,
    model,
    groupMode,
    targetTitle,
    targetSubtitle,
    teacherNip,
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    pdfFont,
    leftLogoInfo,
    rightLogoInfo,
    kepsekSigInfo,
    guruSigInfo,
    stampInfo,
    signerName: signer.name,
    signerNip: signer.nip,
    signerRoleLabel: signer.roleLabel,
    signaturePosition: sigPos,
  });

  doc.save(`${filenameBase}.pdf`);
}

export async function exportAllTeachersMatrixToPdf(options: {
  db: PortalDatabase;
  schedules: TeachingSchedule[];
  visualTheme: MatrixVisualTheme;
  showKop: boolean;
  showTimeSlots: boolean;
  showSignature: boolean;
  paperSize: PaperSizeId;
  filenameBase: string;
  signaturePosition?: SignaturePositionSettings;
}) {
  const {
    db,
    schedules,
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    paperSize,
    filenameBase,
    signaturePosition,
  } = options;

  const teacherGroups = new Map<string, TeachingSchedule[]>();
  schedules.forEach((sc) => {
    const name = sc.teacherName.trim() || 'Guru Belum Ditentukan';
    const arr = teacherGroups.get(name) || [];
    arr.push(sc);
    teacherGroups.set(name, arr);
  });

  const sortedTeachers = Array.from(teacherGroups.keys()).sort((a, b) => a.localeCompare(b, 'id'));
  if (sortedTeachers.length === 0) return;

  const paperCfg = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;
  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: paperCfg.jsPdfFormat,
  });

  const sigPos = signaturePosition ?? db.settings.signaturePosition;
  const showSigImage = db.settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, stampInfo] = await Promise.all([
    showKop ? imageUrlToPngWithMeta(db.settings.kopSurat.logoLeft) : Promise.resolve(null),
    showKop ? imageUrlToPngWithMeta(db.settings.kopSurat.logoRight) : Promise.resolve(null),
    showSignature && showSigImage
      ? imageUrlToPngWithMeta(db.settings.principalSignatureImage)
      : Promise.resolve(null),
    showSignature && sigPos.showStamp
      ? imageUrlToPngWithMeta(principalStampImage)
      : Promise.resolve(null),
  ]);

  for (let i = 0; i < sortedTeachers.length; i++) {
    if (i > 0) doc.addPage();
    const tName = sortedTeachers[i];
    const tSchedules = teacherGroups.get(tName) || [];
    const model = buildScheduleMatrixModel({
      schedules: tSchedules,
      effectiveDayMode: db.settings.effectiveDayMode,
      minPeriodCount: 10,
      lessonPeriodSlots: db.settings.lessonPeriodSlots,
      lessonBreakSlots: db.settings.lessonBreakSlots,
    });
    const matchedT = db.teachers.find(
      (t) => t.name.trim().toLowerCase() === tName.toLowerCase()
    );
    const matchedAcc = db.accounts.find(
      (a) => a.name.trim().toLowerCase() === tName.toLowerCase()
    );
    const guruSigInfo =
      showSignature && showSigImage && matchedAcc?.signatureImage
        ? await imageUrlToPngWithMeta(matchedAcc.signatureImage)
        : null;

    renderMatrixPageToPdf({
      doc,
      db,
      model,
      groupMode: 'teacher',
      targetTitle: tName,
      targetSubtitle: model.uniqueSubjects.join(', '),
      teacherNip: matchedT?.nip || matchedAcc?.nip || '',
      visualTheme,
      showKop,
      showTimeSlots,
      showSignature,
      pdfFont: 'helvetica',
      leftLogoInfo,
      rightLogoInfo,
      kepsekSigInfo,
      guruSigInfo,
      stampInfo,
      signerName: tName,
      signerNip: matchedT?.nip || matchedAcc?.nip || '-',
      signerRoleLabel: 'Guru Mata Pelajaran',
      signaturePosition: sigPos,
    });
  }

  doc.save(`${filenameBase}.pdf`);
}

// ---------------------------------------------------------------------------
// 3. HTML Builder for Direct Print & Word (.doc) Export
// ---------------------------------------------------------------------------
async function buildScheduleMatrixHtml(
  options: ScheduleMatrixExportOptions & { forWord?: boolean }
): Promise<string> {
  const {
    db,
    schedules,
    groupMode,
    targetTitle,
    targetSubtitle = '',
    teacherNip = '',
    visualTheme,
    showKop,
    showTimeSlots,
    showSignature,
    paperSize,
    fontFamily = 'Times New Roman',
    overrideAccountId,
    forWord = false,
  } = options;

  const { settings, session } = db;
  const model = buildScheduleMatrixModel({
    schedules,
    effectiveDayMode: settings.effectiveDayMode,
    minPeriodCount: 10,
    lessonPeriodSlots: settings.lessonPeriodSlots,
    lessonBreakSlots: settings.lessonBreakSlots,
  });

  const isFormal = visualTheme === 'formal';
  const signer = resolveActiveSigner(db, overrideAccountId);
  const sigPos = options.signaturePosition ?? settings.signaturePosition;
  const sigGeo = resolveMatrixSigGeometry(sigPos);
  const showSigImage = settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, guruSigInfo, stampInfo] =
    await Promise.all([
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoLeft) : Promise.resolve(null),
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoRight) : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(settings.principalSignatureImage)
        : Promise.resolve(null),
      showSignature && showSigImage
        ? imageUrlToPngWithMeta(signer.signatureImage)
        : Promise.resolve(null),
      showSignature && sigPos.showStamp
        ? imageUrlToPngWithMeta(principalStampImage)
        : Promise.resolve(null),
    ]);

  const kopHtml = showKop
    ? (() => {
        const kopFontCss = getPrintFontCss(settings.kopSurat.fontFamily);
        const kopLeftPx = Math.max(28, Math.min(150, settings.kopSurat.logoLeftSize ?? 72));
        const kopRightPx = Math.max(28, Math.min(150, settings.kopSurat.logoRightSize ?? 72));
        const kopLeftColPx = Math.max(76, kopLeftPx + 14);
        const kopRightColPx = Math.max(76, kopRightPx + 14);
        const leftTag = leftLogoInfo
          ? (() => {
              const d = fitContainDimensions(leftLogoInfo.width, leftLogoInfo.height, kopLeftPx, kopLeftPx);
              const w = Math.round(d.width);
              const h = Math.round(d.height);
              return `<img src="${leftLogoInfo.dataUrl}" width="${w}" height="${h}" style="width:${w}px; height:${h}px; display:inline-block;" />`;
            })()
          : '';
        const rightTag = rightLogoInfo
          ? (() => {
              const d = fitContainDimensions(rightLogoInfo.width, rightLogoInfo.height, kopRightPx, kopRightPx);
              const w = Math.round(d.width);
              const h = Math.round(d.height);
              return `<img src="${rightLogoInfo.dataUrl}" width="${w}" height="${h}" style="width:${w}px; height:${h}px; display:inline-block;" />`;
            })()
          : '';
        const kopLineHeightPct = Math.round(normalizeKopLineSpacing(settings.kopSurat.lineSpacing) * 100);
        const linesHtml = KOP_LINE_KEYS.map((key, idx) => {
          const text = settings.kopSurat[key];
          if (!text) return '';
          const s = resolveKopLineStyle(settings.kopSurat, key);
          const styles = [
            'margin:0',
            'padding:0',
            `line-height:${kopLineHeightPct}%`,
            `font-size:${s.fontSize}pt`,
            `font-weight:${s.bold ? 'bold' : 'normal'}`,
            `font-style:${s.italic ? 'italic' : 'normal'}`,
            `text-decoration:${s.underline ? 'underline' : 'none'}`,
            `text-align:${s.align}`,
            s.align === 'justify' ? 'text-align-last:justify' : '',
            idx < 3 ? 'text-transform:uppercase' : '',
            key === 'line4' ? 'margin-top:3px' : '',
          ]
            .filter(Boolean)
            .join('; ');
          return `<div style="${styles};">${escapeHtml(text)}</div>`;
        }).join('');

        return `
          <div data-kop-wrapper="true" style="border-bottom:4px double #000000; mso-border-bottom-alt:thick-thin-medium-gap windowtext 3pt; padding-bottom:10px; margin-bottom:16px; color:#000000;">
            <table data-layout-table="true" style="width:100%; border-collapse:collapse;">
              <tr>
                <td style="width:${kopLeftColPx}px; text-align:center; vertical-align:middle; padding:0 6px; border:none;">${leftTag}</td>
                <td style="font-family:${kopFontCss}; vertical-align:middle; line-height:${kopLineHeightPct}%; padding:0 4px; border:none;">${linesHtml}</td>
                <td style="width:${kopRightColPx}px; text-align:center; vertical-align:middle; padding:0 6px; border:none;">${rightTag}</td>
              </tr>
            </table>
          </div>
        `;
      })()
    : '';

  const bannerHtml = isFormal
    ? `
      <div style="text-align:center; margin-bottom:10px;">
        <div style="font-size:16pt; font-weight:800; color:#000000;">${escapeHtml(targetTitle)}</div>
        <div style="font-size:9pt; color:#334155; margin-top:2px;">
          ${escapeHtml(
            [
              targetSubtitle,
              teacherNip ? `NIP. ${teacherNip}` : '',
              `TA ${session.academicYear} · Semester ${session.semester}`,
              `${model.totalJp} JP/Minggu`,
            ]
              .filter(Boolean)
              .join(' · ')
          )}
        </div>
      </div>
    `
    : `
      <table data-layout-table="true" style="width:100%; border-collapse:collapse; background:#1e1b4b; color:#ffffff; border-radius:10px; margin-bottom:12px;">
        <tr>
          <td style="padding:12px 16px; vertical-align:middle; border:none;">
            <div style="font-size:7.5pt; font-weight:700; color:#c7d2fe; letter-spacing:0.04em;">
              ${escapeHtml(settings.schoolName.toUpperCase())} · JADWAL MENGAJAR MINGGUAN · TA ${escapeHtml(session.academicYear)} (${escapeHtml(session.semester.toUpperCase())})
            </div>
            <div style="font-size:14pt; font-weight:800; color:#ffffff; margin-top:2px;">${escapeHtml(targetTitle)}</div>
            ${
              targetSubtitle || teacherNip
                ? `<div style="font-size:8.5pt; color:#e0e7ff; margin-top:2px;">${escapeHtml(
                    [targetSubtitle, teacherNip ? `NIP. ${teacherNip}` : '']
                      .filter(Boolean)
                      .join(' · ')
                  )}</div>`
                : ''
            }
          </td>
          <td style="width:210px; padding:10px 14px; text-align:center; vertical-align:middle; border:none;">
            <div style="background:#312e81; padding:8px 10px; border-radius:8px; color:#ffffff;">
              <div style="font-size:11pt; font-weight:800;">${model.totalJp} JP · ${model.totalSessions} Sesi · ${model.uniqueClasses.length} Kelas</div>
              <div style="font-size:7pt; color:#c7d2fe; margin-top:2px;">Rekap Mingguan</div>
            </div>
          </td>
        </tr>
      </table>
    `;

  const thCells = model.periods
    .map(
      (col) => `
      <th style="border:1px solid ${isFormal ? '#0f172a' : '#cbd5e1'}; background:#f1f5f9; padding:5px 4px; text-align:center; width:${(88 / model.periods.length).toFixed(2)}%;">
        <div style="font-size:11pt; font-weight:800; color:#0f172a;">${col.period}</div>
        ${
          showTimeSlots && col.timeRange
            ? `<div style="font-size:6.5pt; font-weight:600; color:#475569; margin-top:1px; white-space:nowrap;">${escapeHtml(col.timeRange)}</div>`
            : ''
        }
      </th>`
    )
    .join('');

  const bodyRowsHtml = model.rows
    .map((row) => {
      const cellsHtml = row.cells
        .map((cell) => {
          if (cell.blocks.length === 0) {
            return `<td colspan="${cell.colSpan}" style="border:1px solid ${isFormal ? '#1e293b' : '#cbd5e1'}; background:${isFormal ? '#ffffff' : '#fafbfc'}; padding:4px;">&nbsp;</td>`;
          }
          const blocksHtml = cell.blocks
            .map((block, idx) => {
              const pal = isFormal ? FORMAL_BW_PALETTE : block.palette;
              const cornerLeft = getBlockCornerLeft(block, groupMode);
              const cornerRight = getBlockCornerRight(block);
              const primaryText = getBlockPrimaryText(block, groupMode);
              const secondaryText = getBlockSecondaryText(block, groupMode);
              return `
                <div style="background:${pal.bg}; border:1px solid ${pal.border}; border-top:${isFormal ? '1px solid #0f172a' : `3px solid ${pal.topBar}`}; border-radius:${isFormal ? '0' : '5px'}; padding:4px 6px; ${idx > 0 ? 'margin-top:4px;' : ''}">
                  <table data-layout-table="true" style="width:100%; border-collapse:collapse;">
                    <tr>
                      <td style="font-size:6.5pt; font-weight:700; color:${pal.badgeText}; text-align:left; border:none; padding:0;">${escapeHtml(cornerLeft)}</td>
                      <td style="font-size:6.5pt; font-weight:600; color:${pal.subColor}; text-align:right; border:none; padding:0;">${escapeHtml(cornerRight)}</td>
                    </tr>
                  </table>
                  <div style="font-size:10.5pt; font-weight:800; color:${pal.titleColor}; text-align:center; margin:4px 0 2px 0;">${escapeHtml(primaryText)}</div>
                  <div style="font-size:7pt; font-weight:600; color:${pal.subColor}; text-align:center;">${escapeHtml(secondaryText)}</div>
                </div>
              `;
            })
            .join('');
          return `<td colspan="${cell.colSpan}" style="border:1px solid ${isFormal ? '#1e293b' : '#cbd5e1'}; background:#ffffff; padding:4px; vertical-align:middle;">${blocksHtml}</td>`;
        })
        .join('');

      return `
        <tr>
          <td style="border:1px solid ${isFormal ? '#0f172a' : '#cbd5e1'}; background:#f8fafc; padding:8px 6px; text-align:center; vertical-align:middle; width:12%;">
            ${
              !isFormal
                ? `<div style="display:inline-block; background:#e0e7ff; color:#3730a3; font-size:7pt; font-weight:800; padding:1px 6px; border-radius:4px; margin-bottom:2px;">${row.shortCode}</div>`
                : ''
            }
            <div style="font-size:10.5pt; font-weight:700; color:#0f172a;">${escapeHtml(row.day)}</div>
            ${
              !isFormal && row.totalJp > 0
                ? `<div style="font-size:7pt; color:#64748b; margin-top:2px;">${row.totalJp} JP</div>`
                : ''
            }
          </td>
          ${cellsHtml}
        </tr>
      `;
    })
    .join('');

  let sigHtml = '';
  if (showSignature) {
    const renderSigCardHtml = async (
      topLbl: string,
      roleLbl: string,
      personName: string,
      personNip: string,
      sigInfo: PngImageInfo | null,
      withStamp: boolean,
      sigPx: number,
      sigWidthPx: number | undefined,
      sigOffX: number,
      sigOffY: number,
      blockWidthPx: number
    ) => {
      const alignCenter = sigPos.preset === 'tengah';
      const stampLeft =
        (alignCenter ? 87 : 18) - Math.round(sigGeo.stampWidthPx / 2) + sigGeo.stampOffsetX;
      const stampTop = Math.round((72 - sigGeo.stampSizePx) / 2) + sigGeo.stampOffsetY;
      const isStampStretched = sigGeo.stampWidthPx !== sigGeo.stampSizePx;
      const isSigStretched = Boolean(sigWidthPx && sigWidthPx > 0);
      let mediaHtml = '';

      if (forWord) {
        const comp = await compositeSignatureMediaToPng({
          stampSrc: withStamp && stampInfo ? stampInfo.dataUrl : null,
          stampLeftPx: stampLeft,
          stampTopPx: stampTop,
          stampSizePx: sigGeo.stampSizePx,
          stampWidthPx: isStampStretched ? sigGeo.stampWidthPx : undefined,
          sigSrc: sigInfo ? sigInfo.dataUrl : null,
          sigLeftPx: sigOffX,
          sigTopPx: sigOffY,
          sigHeightPx: sigPx,
          sigMaxWidthPx: Math.round(sigPx * 2.85),
          sigWidthPx: isSigStretched ? sigWidthPx : undefined,
          alignCenter,
          boxWidthPx: blockWidthPx,
          boxHeightPx: 72,
        });
        mediaHtml = comp
          ? `<div style="margin:3px 0;"><img src="${comp.dataUrl}" width="${comp.width}" height="${comp.height}" style="width:${comp.width}px; height:${comp.height}px; display:block;${alignCenter ? ' margin:0 auto;' : ''}" /></div>`
          : `<div style="height:66px; margin:3px 0;">&nbsp;</div>`;
      } else {
        const stampLeftCss = alignCenter
          ? `calc(50% - ${23 + Math.round(sigGeo.stampWidthPx / 2) - sigGeo.stampOffsetX}px)`
          : `${18 - Math.round(sigGeo.stampWidthPx / 2) + sigGeo.stampOffsetX}px`;
        const stampTag =
          withStamp && stampInfo
            ? `<img src="${stampInfo.dataUrl}" style="position:absolute; left:${stampLeftCss}; top:${stampTop}px; width:${sigGeo.stampWidthPx}px; height:${sigGeo.stampSizePx}px; object-fit:${isStampStretched ? 'fill' : 'contain'}; opacity:0.85; mix-blend-mode:multiply; z-index:1;" />`
            : '';
        const sigTag = sigInfo
          ? isSigStretched
            ? `<img src="${sigInfo.dataUrl}" style="position:relative; left:${sigOffX}px; top:${sigOffY}px; z-index:2; width:${sigWidthPx}px; height:${sigPx}px; max-width:none; object-fit:fill;" />`
            : `<img src="${sigInfo.dataUrl}" style="position:relative; left:${sigOffX}px; top:${sigOffY}px; z-index:2; height:${sigPx}px; max-width:${Math.round(sigPx * 2.85)}px; object-fit:contain;" />`
          : '';
        mediaHtml = `<div style="position:relative; height:72px; margin:4px 0; display:flex; align-items:center; justify-content:${alignCenter ? 'center' : 'flex-start'}; overflow:visible;">${stampTag}${sigTag}</div>`;
      }

      return `
        <div style="font-size:9pt; line-height:1.35; text-align:${alignCenter ? 'center' : 'left'};">
          <div>${escapeHtml(topLbl)}</div>
          <div>${escapeHtml(roleLbl)}</div>
          ${mediaHtml}
          <div style="font-weight:bold; text-decoration:underline; text-underline-offset:2px;">${escapeHtml(personName)}</div>
          <div>NIP. ${escapeHtml(personNip || '-')}</div>
        </div>
      `;
    };

    const [kepsekBlockHtml, guruBlockHtml] = await Promise.all([
      renderSigCardHtml(
        'Mengetahui,',
        settings.principalTitle,
        settings.principalName,
        settings.principalNip,
        kepsekSigInfo,
        sigGeo.stampOnKepsek,
        sigGeo.kepsekSigSizePx,
        sigGeo.kepsekSigWidthPx,
        sigGeo.kepsekSigOffsetX,
        sigGeo.kepsekSigOffsetY,
        sigGeo.kepsekBlockWidthPx
      ),
      renderSigCardHtml(
        `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
        signer.roleLabel,
        signer.name,
        signer.nip,
        guruSigInfo,
        sigGeo.stampOnGuru,
        sigGeo.guruSigSizePx,
        sigGeo.guruSigWidthPx,
        sigGeo.guruSigOffsetX,
        sigGeo.guruSigOffsetY,
        sigGeo.guruBlockWidthPx
      ),
    ]);

    if (sigPos.preset === 'bebas') {
      if (forWord) {
        sigHtml = buildWordFreeSigTableHtml([
          { xPct: sigPos.principalX, yPx: sigPos.principalY, html: kepsekBlockHtml },
          { xPct: sigPos.teacherX, yPx: sigPos.teacherY, html: guruBlockHtml },
        ]);
      } else {
        const freeMinH = Math.max(
          210,
          Math.max(sigPos.principalY, sigPos.teacherY) +
            Math.max(
              150,
              sigGeo.kepsekSigSizePx + 96,
              sigGeo.guruSigSizePx + 96,
              sigGeo.stampSizePx + 96
            )
        );
        sigHtml = `
          <div style="position:relative; min-height:${freeMinH}px; margin-top:20px; page-break-inside:avoid;">
            <div style="position:absolute; left:${sigPos.principalX}%; top:${sigPos.principalY}px; width:${sigGeo.kepsekBlockWidthPx}px;">${kepsekBlockHtml}</div>
            <div style="position:absolute; left:${sigPos.teacherX}%; top:${sigPos.teacherY}px; width:${sigGeo.guruBlockWidthPx}px;">${guruBlockHtml}</div>
          </div>
        `;
      }
    } else if (sigPos.preset === 'kiri' || sigPos.preset === 'kanan') {
      const align = sigPos.preset === 'kanan' ? 'right' : 'left';
      sigHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:18px; border-collapse:collapse; page-break-inside:avoid;">
          <tr>
            <td style="border:none; padding:0 16px 14px 16px; text-align:${align};">
              <div style="display:inline-block; width:${sigGeo.kepsekBlockWidthPx}px; text-align:left;">${kepsekBlockHtml}</div>
            </td>
          </tr>
          <tr>
            <td style="border:none; padding:0 16px; text-align:${align};">
              <div style="display:inline-block; width:${sigGeo.guruBlockWidthPx}px; text-align:left;">${guruBlockHtml}</div>
            </td>
          </tr>
        </table>
      `;
    } else {
      const leftBlock = sigPos.preset === 'kanan-kiri' ? guruBlockHtml : kepsekBlockHtml;
      const rightBlock = sigPos.preset === 'kanan-kiri' ? kepsekBlockHtml : guruBlockHtml;
      const leftPad = sigPos.preset === 'tengah' ? '0' : '16px';
      const rightPad = sigPos.preset === 'tengah' ? '0' : '18%';
      sigHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:18px; border-collapse:collapse; page-break-inside:avoid;">
          <tr>
            <td style="width:50%; padding-left:${leftPad}; vertical-align:top; border:none;">
              ${leftBlock}
            </td>
            <td style="width:50%; padding-left:${rightPad}; vertical-align:top; border:none;">
              ${rightBlock}
            </td>
          </tr>
        </table>
      `;
    }
  }

  const paperCfg = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;
  const pageCss = forWord
    ? `${paperCfg.heightMm}mm ${paperCfg.widthMm}mm`
    : `${paperCfg.cssPageSize} landscape`;
  const fontCss = getPrintFontCss(fontFamily);

  return `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8" />
<title>Matriks Jadwal - ${escapeHtml(targetTitle)}</title>
<style>
  @page { size: ${pageCss}; mso-page-orientation: landscape; margin: 10mm; }
  * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  body { font-family: ${fontCss}; color: #0f172a; margin: 0; padding: 0; background: #ffffff; }
  table[data-layout-table="true"] td { border: none !important; }
  table.matrix-table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  table.matrix-table tr { break-inside: avoid; page-break-inside: avoid; }
</style>
</head>
<body>
  ${kopHtml}
  ${bannerHtml}
  <table class="matrix-table">
    <thead>
      <tr>
        <th style="border:1px solid ${isFormal ? '#0f172a' : '#cbd5e1'}; background:#e2e8f0; padding:6px 4px; text-align:center; width:12%;">
          <div style="font-size:9pt; font-weight:800; color:#0f172a;">HARI</div>
          ${showTimeSlots ? '<div style="font-size:6.5pt; font-weight:600; color:#475569;">Jam / Waktu</div>' : ''}
        </th>
        ${thCells}
      </tr>
    </thead>
    <tbody>
      ${bodyRowsHtml}
    </tbody>
  </table>
  ${
    showTimeSlots && model.timetableNotesLine
      ? `<div style="margin-top:6px; font-size:7.5pt; color:#475569;">${escapeHtml(model.timetableNotesLine)}</div>`
      : ''
  }
  ${sigHtml}
  <div style="margin-top:10px; font-size:7.5pt; color:#64748b; display:flex; justify-content:space-between;">
    <span>Dicetak: ${escapeHtml(formatLongDateId(getTodayISO()))} · ${escapeHtml(settings.schoolName)}</span>
    <span>TA ${escapeHtml(session.academicYear)} · Semester ${escapeHtml(session.semester)}</span>
  </div>
</body>
</html>`;
}

export async function exportScheduleMatrixToWordDoc(options: ScheduleMatrixExportOptions) {
  const html = await buildScheduleMatrixHtml({ ...options, forWord: true });
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${options.filenameBase}.doc`;
  a.click();
  URL.revokeObjectURL(url);
}

export async function printScheduleMatrixExact(options: ScheduleMatrixExportOptions) {
  const html = await buildScheduleMatrixHtml({ ...options, forWord: false });
  await printHtmlExactViaIframe(html);
}
