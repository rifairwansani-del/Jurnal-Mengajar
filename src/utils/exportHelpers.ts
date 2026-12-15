import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  KopSuratSettings,
  PaperOrientation,
  PaperSizeId,
  PortalDatabase,
  PrintFontFamily,
  SignaturePositionSettings,
  UserAccount,
} from '../types';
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

export const PAPER_SIZE_CONFIG: Record<
  PaperSizeId,
  {
    label: string;
    shortLabel: string;
    jsPdfFormat: string | [number, number];
    cssPageSize: string;
    widthMm: number;
    heightMm: number;
    portraitMaxW: string;
    landscapeMinW: string;
    landscapeMaxW: string;
  }
> = {
  A4: {
    label: 'A4 (210 × 297 mm)',
    shortLabel: 'A4',
    jsPdfFormat: 'a4',
    cssPageSize: 'A4',
    widthMm: 210,
    heightMm: 297,
    portraitMaxW: 'max-w-[794px]',
    landscapeMinW: 'min-w-[920px]',
    landscapeMaxW: 'max-w-[1123px]',
  },
  F4: {
    label: 'F4 / Folio (215 × 330 mm)',
    shortLabel: 'F4',
    jsPdfFormat: [215, 330],
    cssPageSize: '215mm 330mm',
    widthMm: 215,
    heightMm: 330,
    portraitMaxW: 'max-w-[812px]',
    landscapeMinW: 'min-w-[1000px]',
    landscapeMaxW: 'max-w-[1247px]',
  },
  Letter: {
    label: 'Letter (216 × 279 mm)',
    shortLabel: 'Letter',
    jsPdfFormat: 'letter',
    cssPageSize: 'letter',
    widthMm: 216,
    heightMm: 279,
    portraitMaxW: 'max-w-[816px]',
    landscapeMinW: 'min-w-[900px]',
    landscapeMaxW: 'max-w-[1056px]',
  },
  Legal: {
    label: 'Legal (216 × 356 mm)',
    shortLabel: 'Legal',
    jsPdfFormat: 'legal',
    cssPageSize: 'legal',
    widthMm: 216,
    heightMm: 356,
    portraitMaxW: 'max-w-[816px]',
    landscapeMinW: 'min-w-[1040px]',
    landscapeMaxW: 'max-w-[1344px]',
  },
  A5: {
    label: 'A5 (148 × 210 mm)',
    shortLabel: 'A5',
    jsPdfFormat: 'a5',
    cssPageSize: 'A5',
    widthMm: 148,
    heightMm: 210,
    portraitMaxW: 'max-w-[559px]',
    landscapeMinW: 'min-w-[680px]',
    landscapeMaxW: 'max-w-[794px]',
  },
};

export interface HorizontalLedgerChunk<T> {
  partIndex: number;
  totalParts: number;
  items: T[];
  startIndex: number;
  endIndex: number;
  includeSummary: boolean;
}

export function splitAttendanceColumnsIntoChunks<T>(params: {
  students: { nis?: string; nisn?: string; name?: string }[];
  items: T[];
  usableWidthMm: number;
  orientation: PaperOrientation;
  paperSize: PaperSizeId;
}): { chunks: HorizontalLedgerChunk<T>[]; nameMaxMm: number } {
  const { students, items, usableWidthMm, orientation, paperSize } = params;
  const noMm = 7.5;
  const nisMaxLen = Math.max(3, ...students.map((s) => (s.nis || '').length));
  const nisMm = Math.min(22, Math.max(10, nisMaxLen * 1.7 + 3));
  const nisnMaxLen = Math.max(4, ...students.map((s) => (s.nisn || '-').length));
  const nisnMm = Math.min(25, Math.max(9.5, nisnMaxLen * 1.7 + 3));
  const nameCapMm = orientation === 'portrait' ? (paperSize === 'A5' ? 32 : 44) : 54;
  const nameMaxLen = Math.max(10, ...students.map((s) => (s.name || '').length));
  const nameMm = Math.min(nameCapMm, Math.max(26, nameMaxLen * 1.6 + 4));
  const identityMm = noMm + nisMm + nisnMm + nameMm;

  const summaryMm = 43;
  const dateColMm = 9.8;
  const safetyBufferMm = 3;

  const maxFull = Math.max(1, Math.floor((usableWidthMm - identityMm - safetyBufferMm) / dateColMm));
  const maxWithSummary = Math.max(
    0,
    Math.floor((usableWidthMm - identityMm - summaryMm - safetyBufferMm) / dateColMm)
  );

  if (items.length === 0) {
    return {
      chunks: [
        {
          partIndex: 0,
          totalParts: 1,
          items: [],
          startIndex: 0,
          endIndex: 0,
          includeSummary: true,
        },
      ],
      nameMaxMm: nameMm,
    };
  }

  if (items.length <= maxWithSummary) {
    return {
      chunks: [
        {
          partIndex: 0,
          totalParts: 1,
          items,
          startIndex: 0,
          endIndex: items.length,
          includeSummary: true,
        },
      ],
      nameMaxMm: nameMm,
    };
  }

  const raw: { items: T[]; startIndex: number; endIndex: number; includeSummary: boolean }[] = [];
  let idx = 0;
  while (idx < items.length) {
    const rem = items.length - idx;
    if (rem <= maxWithSummary) {
      raw.push({
        items: items.slice(idx),
        startIndex: idx,
        endIndex: items.length,
        includeSummary: true,
      });
      idx = items.length;
      break;
    }
    if (maxWithSummary === 0) {
      const take = Math.min(rem, maxFull);
      raw.push({
        items: items.slice(idx, idx + take),
        startIndex: idx,
        endIndex: idx + take,
        includeSummary: false,
      });
      idx += take;
      if (idx >= items.length) {
        raw.push({
          items: [],
          startIndex: items.length,
          endIndex: items.length,
          includeSummary: true,
        });
      }
      continue;
    }
    let take = Math.min(rem, maxFull);
    if (rem - take === 0) {
      const keepForSummary = Math.min(maxWithSummary, Math.max(2, Math.floor(rem / 2)));
      take = Math.max(1, rem - keepForSummary);
    }
    raw.push({
      items: items.slice(idx, idx + take),
      startIndex: idx,
      endIndex: idx + take,
      includeSummary: false,
    });
    idx += take;
  }

  const totalParts = raw.length;
  return {
    chunks: raw.map((c, pIdx) => ({
      ...c,
      partIndex: pIdx,
      totalParts,
    })),
    nameMaxMm: nameMm,
  };
}

export interface ActiveSignerInfo {
  name: string;
  nip: string;
  roleLabel: string;
  signatureImage: string;
  schoolStampImage: string;
}

export function resolvePrincipalStampImage(db: PortalDatabase): string {
  const kepsekAcc = db.accounts.find(
    (a) => a.role === 'Kepala Sekolah' && a.status === 'Aktif' && Boolean(a.schoolStampImage)
  );
  return kepsekAcc?.schoolStampImage || db.settings.defaultSchoolStampImage || '';
}

export function mapPrintFontToPdf(fontFamily?: PrintFontFamily): 'times' | 'helvetica' {
  return !fontFamily || fontFamily === 'Times New Roman' || fontFamily === 'Georgia'
    ? 'times'
    : 'helvetica';
}

export type PdfLogoInput = string | PngImageInfo | null;

function resolvePdfLogoInfo(input: PdfLogoInput): { dataUrl: string; width: number; height: number } | null {
  if (!input) return null;
  if (typeof input === 'string') return { dataUrl: input, width: 1, height: 1 };
  return input;
}

export function drawPdfKopSurat(params: {
  doc: jsPDF;
  kop: KopSuratSettings;
  leftLogoPng: PdfLogoInput;
  rightLogoPng: PdfLogoInput;
  logoLeftPx?: number;
  logoRightPx?: number;
  marginX: number;
  startY: number;
  fallbackFont?: 'times' | 'helvetica';
}): number {
  const {
    doc,
    kop,
    marginX,
    startY,
    fallbackFont = 'times',
  } = params;
  const leftLogo = resolvePdfLogoInfo(params.leftLogoPng);
  const rightLogo = resolvePdfLogoInfo(params.rightLogoPng);
  const pageWidth = doc.internal.pageSize.getWidth();
  const logoLeftPx = Math.max(28, Math.min(150, params.logoLeftPx ?? kop.logoLeftSize ?? 72));
  const logoRightPx = Math.max(28, Math.min(150, params.logoRightPx ?? kop.logoRightSize ?? 72));
  const PX_TO_MM = 0.264583;
  const logoLeftBoxMm = Math.round(logoLeftPx * PX_TO_MM * 10) / 10;
  const logoRightBoxMm = Math.round(logoRightPx * PX_TO_MM * 10) / 10;
  const logoLeftColMm = Math.max(19, logoLeftBoxMm + 2.5);
  const logoRightColMm = Math.max(19, logoRightBoxMm + 2.5);

  const textLeftX = marginX + (leftLogo ? logoLeftColMm + 2 : 0);
  const textRightX = pageWidth - marginX - (rightLogo ? logoRightColMm + 2 : 0);
  const textMaxWidth = Math.max(40, textRightX - textLeftX);
  const textCenterX = (textLeftX + textRightX) / 2;
  const kopPdfFont = kop.fontFamily ? mapPrintFontToPdf(kop.fontFamily) : fallbackFont;
  const lineSpacing = normalizeKopLineSpacing(kop.lineSpacing);

  const preparedLines = KOP_LINE_KEYS.map((key, idx) => {
    const raw = kop[key];
    if (!raw) return null;
    const style = resolveKopLineStyle(kop, key);
    const jsStyle =
      style.bold && style.italic
        ? 'bolditalic'
        : style.bold
        ? 'bold'
        : style.italic
        ? 'italic'
        : 'normal';
    doc.setFont(kopPdfFont, jsStyle);
    doc.setFontSize(style.fontSize);
    const text = idx < 3 ? raw.toUpperCase() : raw;
    const wrapped = doc.splitTextToSize(text, textMaxWidth) as string[];
    const lineHeightMm = Math.max(2.4, style.fontSize * 0.352778 * lineSpacing);
    const extraTopMm = key === 'line4' ? 0.8 : 0;
    return { style, jsStyle, wrapped, lineHeightMm, extraTopMm };
  }).filter((item): item is NonNullable<typeof item> => Boolean(item));

  const textHeightMm = preparedLines.reduce(
    (sum, item) => sum + item.extraTopMm + item.wrapped.length * item.lineHeightMm,
    0
  );
  const kopContentHeightMm = Math.max(
    textHeightMm,
    leftLogo ? logoLeftBoxMm : 0,
    rightLogo ? logoRightBoxMm : 0
  );

  if (leftLogo) {
    const fitted = fitContainDimensions(leftLogo.width, leftLogo.height, logoLeftBoxMm, logoLeftBoxMm);
    const x = marginX + (logoLeftColMm - fitted.width) / 2;
    const y = startY + Math.max(0, (kopContentHeightMm - fitted.height) / 2);
    doc.addImage(leftLogo.dataUrl, 'PNG', x, y, fitted.width, fitted.height);
  }
  if (rightLogo) {
    const fitted = fitContainDimensions(rightLogo.width, rightLogo.height, logoRightBoxMm, logoRightBoxMm);
    const x = pageWidth - marginX - logoRightColMm + (logoRightColMm - fitted.width) / 2;
    const y = startY + Math.max(0, (kopContentHeightMm - fitted.height) / 2);
    doc.addImage(rightLogo.dataUrl, 'PNG', x, y, fitted.width, fitted.height);
  }

  let boxTopMm = startY + Math.max(0, (kopContentHeightMm - textHeightMm) / 2);
  doc.setDrawColor(0, 0, 0);

  preparedLines.forEach(({ style, jsStyle, wrapped, lineHeightMm, extraTopMm }) => {
    boxTopMm += extraTopMm;
    doc.setFont(kopPdfFont, jsStyle);
    doc.setFontSize(style.fontSize);
    const fontMm = style.fontSize * 0.352778;
    const capMm = fontMm * 0.72;
    const baselineOffsetMm = Math.max(capMm * 0.95, (lineHeightMm + capMm) / 2);
    const underlineOffsetMm = Math.max(0.5, fontMm * 0.16);

    wrapped.forEach((wLine) => {
      const baselineY = boxTopMm + baselineOffsetMm;
      if (style.align === 'left') {
        doc.text(wLine, textLeftX, baselineY, { align: 'left' });
      } else if (style.align === 'right') {
        doc.text(wLine, textRightX, baselineY, { align: 'right' });
      } else if (style.align === 'justify') {
        doc.text(wLine, textLeftX, baselineY, { align: 'justify', maxWidth: textMaxWidth });
      } else {
        doc.text(wLine, textCenterX, baselineY, { align: 'center' });
      }

      if (style.underline) {
        const textWidth = Math.min(textMaxWidth, doc.getTextWidth(wLine));
        let uStartX = textCenterX - textWidth / 2;
        let uEndX = textCenterX + textWidth / 2;
        if (style.align === 'left') {
          uStartX = textLeftX;
          uEndX = textLeftX + textWidth;
        } else if (style.align === 'right') {
          uStartX = textRightX - textWidth;
          uEndX = textRightX;
        } else if (style.align === 'justify') {
          uStartX = textLeftX;
          uEndX = wLine.includes(' ') ? textRightX : textLeftX + textWidth;
        }
        doc.setLineWidth(Math.max(0.2, style.fontSize * 0.025));
        doc.line(uStartX, baselineY + underlineOffsetMm, uEndX, baselineY + underlineOffsetMm);
      }

      boxTopMm += lineHeightMm;
    });
  });

  // 2.65mm (~10px) paddingBottom above double border matching Live Preview 1:1
  const lineY = startY + kopContentHeightMm + 2.65;
  doc.setLineWidth(0.75);
  doc.line(marginX, lineY, pageWidth - marginX, lineY);
  doc.setLineWidth(0.3);
  doc.line(marginX, lineY + 1.0, pageWidth - marginX, lineY + 1.0);
  // 1.0mm bottom rule + ~4.2mm (16px) marginBottom + ~4.0mm 12pt title ascent = 9.2mm
  return lineY + 9.2;
}

export function resolveActiveSigner(
  db: PortalDatabase,
  overrideAccountId?: string
): ActiveSignerInfo {
  const { accounts, teachers, settings, session } = db;
  let account: UserAccount | undefined;
  if (overrideAccountId) {
    account = accounts.find((a) => a.id === overrideAccountId);
  }
  if (!account && session.accountId) {
    account = accounts.find((a) => a.id === session.accountId);
  }
  if (!account && session.email) {
    account = accounts.find(
      (a) => a.email.trim().toLowerCase() === session.email.trim().toLowerCase()
    );
  }

  const signerEmailLower = (account?.email || session.email || '').trim().toLowerCase();
  const signerNipLower = (account?.nip || '').trim().toLowerCase();
  const signerNameLower = (account?.name || session.userName || '').trim().toLowerCase();
  const matchedTeacher = teachers.find((t) => {
    if (signerEmailLower && (t.email || '').trim().toLowerCase() === signerEmailLower) return true;
    if (signerNipLower && (t.nip || '').trim().toLowerCase() === signerNipLower) return true;
    if (signerNameLower && (t.name || '').trim().toLowerCase() === signerNameLower) return true;
    return false;
  });

  const roleLabel =
    account?.role && account.role !== 'Admin'
      ? account.role
      : matchedTeacher?.position && matchedTeacher.position !== 'Admin / Operator Sekolah'
      ? matchedTeacher.position
      : 'Guru Mata Pelajaran';

  return {
    name: account?.name || session.userName || settings.teacherName,
    nip: account?.nip || matchedTeacher?.nip || settings.teacherNip,
    roleLabel,
    signatureImage: account?.signatureImage || '',
    schoolStampImage: resolvePrincipalStampImage(db),
  };
}

export function exportRowsToXlsx(
  sheetName: string,
  headers: string[],
  rows: (string | number)[][],
  filename: string
) {
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  XLSX.writeFile(wb, filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`);
}

export function exportRowsToXls(
  sheetName: string,
  headers: string[],
  rows: (string | number)[][],
  filename: string
) {
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  XLSX.writeFile(wb, filename.endsWith('.xls') ? filename : `${filename}.xls`, {
    bookType: 'biff8',
  });
}

function escapeHtml(value: string | number): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function buildWordFreeSigTableHtml(
  items: { xPct: number; yPx: number; html: string }[]
): string {
  const valid = items.filter((it) => it.html.trim() !== '');
  if (valid.length === 0) return '';
  if (valid.length === 1) {
    const only = valid[0];
    const leftPct = Math.max(0, Math.min(82, only.xPct));
    return `
      <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse;">
        <tr>
          ${leftPct > 0 ? `<td style="width:${leftPct}%; border:none; padding:0;"></td>` : ''}
          <td style="vertical-align:top; border:none; padding:${Math.max(0, only.yPx)}px 0 0 0;">${only.html}</td>
        </tr>
      </table>
    `;
  }

  const sorted = [...valid].sort((a, b) => a.xPct - b.xPct);
  const first = sorted[0];
  const second = sorted[1];
  const verticalOverlap = Math.abs(second.xPct - first.xPct) < 22 && Math.abs(second.yPx - first.yPx) >= 50;

  if (verticalOverlap) {
    const byY = [...valid].sort((a, b) => a.yPx - b.yPx);
    return byY
      .map(
        (it, idx) => `
      <table data-layout-table="true" style="width:100%; margin-top:${idx === 0 ? 26 : 16}px; border-collapse:collapse;">
        <tr>
          ${it.xPct > 0 ? `<td style="width:${Math.min(82, it.xPct)}%; border:none; padding:0;"></td>` : ''}
          <td style="vertical-align:top; border:none; padding:0;">${it.html}</td>
        </tr>
      </table>`
      )
      .join('');
  }

  const leftSpacer = Math.max(0, Math.min(72, first.xPct));
  const secondX = Math.max(leftSpacer + 20, Math.min(84, second.xPct));
  const firstWidth = Math.max(20, Math.min(36, secondX - leftSpacer));
  const gapSpacer = Math.max(0, secondX - leftSpacer - firstWidth);

  return `
    <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse;">
      <tr>
        ${leftSpacer > 0 ? `<td style="width:${leftSpacer}%; border:none; padding:0;"></td>` : ''}
        <td style="width:${firstWidth}%; vertical-align:top; border:none; padding:${Math.max(0, first.yPx)}px 0 0 0;">${first.html}</td>
        ${gapSpacer > 0 ? `<td style="width:${gapSpacer}%; border:none; padding:0;"></td>` : ''}
        <td style="vertical-align:top; border:none; padding:${Math.max(0, second.yPx)}px 0 0 0;">${second.html}</td>
      </tr>
    </table>
  `;
}

function getWordPageSizeCss(paperSize: PaperSizeId, orientation: PaperOrientation, fallbackCss?: string): string {
  const cfg = PAPER_SIZE_CONFIG[paperSize];
  if (!cfg) {
    return `${fallbackCss || 'A4'} ${orientation}`;
  }
  const w = orientation === 'landscape' ? cfg.heightMm : cfg.widthMm;
  const h = orientation === 'landscape' ? cfg.widthMm : cfg.heightMm;
  return `${w}mm ${h}mm`;
}

async function buildOfficialPrintHtml(options: {
  db: PortalDatabase;
  title: string;
  subtitle?: string;
  headers: string[];
  rows: (string | number)[][];
  orientation?: PaperOrientation;
  paperSize?: PaperSizeId;
  cssPageSize?: string;
  fontFamily?: PrintFontFamily;
  showKop?: boolean;
  showTtdKepsek?: boolean;
  showTtdGuru?: boolean;
  overrideAccountId?: string;
  forWord?: boolean;
}): Promise<string> {
  const {
    db,
    title,
    subtitle = '',
    headers,
    rows,
    orientation = 'landscape',
    paperSize = 'A4',
    cssPageSize,
    fontFamily = 'Times New Roman',
    showKop = true,
    showTtdKepsek = true,
    showTtdGuru = true,
    overrideAccountId,
    forWord = false,
  } = options;

  const resolvedCssPageSize = cssPageSize || PAPER_SIZE_CONFIG[paperSize]?.cssPageSize || 'A4';
  const wordPageSize = getWordPageSizeCss(paperSize, orientation, resolvedCssPageSize);
  const { settings } = db;
  const signer = resolveActiveSigner(db, overrideAccountId);
  const sigPos: SignaturePositionSettings = settings.signaturePosition;

  const showSigImage = settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, guruSigInfo, stampInfo] =
    await Promise.all([
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoLeft) : Promise.resolve(null),
      showKop ? imageUrlToPngWithMeta(settings.kopSurat.logoRight) : Promise.resolve(null),
      showTtdKepsek && showSigImage
        ? imageUrlToPngWithMeta(settings.principalSignatureImage)
        : Promise.resolve(null),
      showTtdGuru && showSigImage
        ? imageUrlToPngWithMeta(signer.signatureImage)
        : Promise.resolve(null),
      sigPos.showStamp ? imageUrlToPngWithMeta(principalStampImage) : Promise.resolve(null),
    ]);

  const kopLeftPx = Math.max(28, Math.min(150, settings.kopSurat.logoLeftSize ?? 72));
  const kopRightPx = Math.max(28, Math.min(150, settings.kopSurat.logoRightSize ?? 72));
  const kopLeftColPx = Math.max(76, kopLeftPx + 14);
  const kopRightColPx = Math.max(76, kopRightPx + 14);
  const kopFontCss = getPrintFontCss(settings.kopSurat.fontFamily);
  const bodyFontCss = getPrintFontCss(fontFamily);
  const kopLineSpacing = normalizeKopLineSpacing(settings.kopSurat.lineSpacing);
  const kopLineHeightPct = Math.round(kopLineSpacing * 100);

  const leftLogoTag = leftLogoInfo
    ? (() => {
        const d = fitContainDimensions(leftLogoInfo.width, leftLogoInfo.height, kopLeftPx, kopLeftPx);
        const w = Math.round(d.width);
        const h = Math.round(d.height);
        return `<img src="${leftLogoInfo.dataUrl}" width="${w}" height="${h}" style="width:${w}px; height:${h}px; display:inline-block;" />`;
      })()
    : '';

  const rightLogoTag = rightLogoInfo
    ? (() => {
        const d = fitContainDimensions(rightLogoInfo.width, rightLogoInfo.height, kopRightPx, kopRightPx);
        const w = Math.round(d.width);
        const h = Math.round(d.height);
        return `<img src="${rightLogoInfo.dataUrl}" width="${w}" height="${h}" style="width:${w}px; height:${h}px; display:inline-block;" />`;
      })()
    : '';

  const kopLinesHtml = KOP_LINE_KEYS.map((key, idx) => {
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

  const kopHtml = showKop
    ? `
      <div data-kop-wrapper="true" style="border-bottom:4px double #000000; mso-border-bottom-alt:thick-thin-medium-gap windowtext 3pt; padding-bottom:10px; margin-bottom:16px;">
        <table data-layout-table="true" style="width:100%; border-collapse:collapse;">
          <tr>
            <td style="width:${kopLeftColPx}px; text-align:center; vertical-align:middle; padding:0 6px; border:none;">
              ${leftLogoTag}
            </td>
            <td style="font-family:${kopFontCss}; vertical-align:middle; line-height:${kopLineHeightPct}%; padding:0 4px; border:none;">
              ${kopLinesHtml}
            </td>
            <td style="width:${kopRightColPx}px; text-align:center; vertical-align:middle; padding:0 6px; border:none;">
              ${rightLogoTag}
            </td>
          </tr>
        </table>
      </div>
    `
    : '';

  const kepsekSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.principalSignatureSize ?? sigPos.signatureSize ?? 60)
  );
  const kepsekSigWidthPx =
    sigPos.principalSignatureWidth && sigPos.principalSignatureWidth > 0
      ? Math.max(20, Math.min(480, sigPos.principalSignatureWidth))
      : undefined;
  const guruSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.teacherSignatureSize ?? sigPos.signatureSize ?? 60)
  );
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
  const stampLeftPx =
    (sigPos.preset === 'tengah' ? 87 : 18) - Math.round(stampWidthPx / 2) + stampOffsetX;
  const stampTopPx = Math.round((72 - stampSizePx) / 2) + stampOffsetY;

  const buildSigMediaHtml = async (
    sigInfo: PngImageInfo | null,
    withStamp: boolean,
    sigPx: number,
    sigWidthPx: number | undefined,
    sigOffsetX: number,
    sigOffsetY: number,
    boxWidthPx: number
  ): Promise<string> => {
    const maxSigW = Math.round(sigPx * 2.85);
    if (forWord) {
      const comp = await compositeSignatureMediaToPng({
        stampSrc: withStamp && stampInfo ? stampInfo.dataUrl : null,
        stampLeftPx,
        stampTopPx,
        stampSizePx,
        stampWidthPx,
        sigSrc: sigInfo ? sigInfo.dataUrl : null,
        sigLeftPx: sigOffsetX,
        sigTopPx: sigOffsetY,
        sigHeightPx: sigPx,
        sigMaxWidthPx: maxSigW,
        sigWidthPx,
        alignCenter: sigPos.preset === 'tengah',
        boxWidthPx,
        boxHeightPx: 72,
      });
      if (!comp) return `<div style="height:72px; margin:4px 0;">&nbsp;</div>`;
      return `<div style="margin:4px 0;"><img src="${comp.dataUrl}" width="${comp.width}" height="${comp.height}" style="width:${comp.width}px; height:${comp.height}px; display:block;" /></div>`;
    }

    const stampTag =
      withStamp && stampInfo
        ? (() => {
            if (stampWidthPx !== stampSizePx) {
              return `<img src="${stampInfo.dataUrl}" width="${stampWidthPx}" height="${stampSizePx}" style="position:absolute; left:${stampLeftPx}px; top:${stampTopPx}px; width:${stampWidthPx}px; height:${stampSizePx}px; object-fit:fill; opacity:0.85; mix-blend-mode:multiply;" />`;
            }
            const d = fitContainDimensions(stampInfo.width, stampInfo.height, stampWidthPx, stampSizePx);
            const w = Math.round(d.width);
            const h = Math.round(d.height);
            return `<img src="${stampInfo.dataUrl}" width="${w}" height="${h}" style="position:absolute; left:${stampLeftPx}px; top:${stampTopPx}px; width:${w}px; height:${h}px; object-fit:contain; opacity:0.85; mix-blend-mode:multiply;" />`;
          })()
        : '';

    const sigTag = sigInfo
      ? (() => {
          if (sigWidthPx && sigWidthPx > 0) {
            return `<img src="${sigInfo.dataUrl}" width="${sigWidthPx}" height="${sigPx}" style="position:relative; z-index:2; left:${sigOffsetX}px; top:${sigOffsetY}px; width:${sigWidthPx}px; height:${sigPx}px; object-fit:fill; margin-top:${Math.round((72 - sigPx) / 2)}px;" />`;
          }
          const d = fitContainDimensions(sigInfo.width, sigInfo.height, maxSigW, sigPx);
          const w = Math.round(d.width);
          const h = Math.round(d.height);
          return `<img src="${sigInfo.dataUrl}" width="${w}" height="${h}" style="position:relative; z-index:2; left:${sigOffsetX}px; top:${sigOffsetY}px; width:${w}px; height:${h}px; object-fit:contain; margin-top:${Math.round((72 - h) / 2)}px;" />`;
        })()
      : '';

    return `
      <div style="position:relative; height:72px; margin:4px 0; overflow:visible;">
        ${stampTag}
        ${sigTag}
      </div>
    `;
  };

  const renderSigBox = async (
    topLabel: string,
    roleTitle: string,
    personName: string,
    personNip: string,
    sigInfo: PngImageInfo | null,
    withStamp: boolean,
    sigPx: number,
    sigWidthPx: number | undefined,
    sigOffsetX: number,
    sigOffsetY: number,
    boxWidthPx: number
  ) => {
    const mediaHtml = await buildSigMediaHtml(
      sigInfo,
      withStamp,
      sigPx,
      sigWidthPx,
      sigOffsetX,
      sigOffsetY,
      boxWidthPx
    );
    return `
      <div style="font-size:9.5pt; line-height:1.35; text-align:${sigPos.preset === 'tengah' ? 'center' : 'left'};">
        <div style="margin:0;">${escapeHtml(topLabel)}</div>
        <div style="margin:0;">${escapeHtml(roleTitle)}</div>
        ${mediaHtml}
        <div style="margin:0; font-weight:bold; text-decoration:underline;">${escapeHtml(personName)}</div>
        <div style="margin:0;">NIP. ${escapeHtml(personNip || '-')}</div>
      </div>
    `;
  };

  const stampOnKepsek = sigPos.showStamp;
  const stampOnGuru = false;

  const [kepsekBox, guruBox] = await Promise.all([
    showTtdKepsek
      ? renderSigBox(
          'Mengetahui,',
          settings.principalTitle,
          settings.principalName,
          settings.principalNip,
          kepsekSigInfo,
          stampOnKepsek,
          kepsekSigSizePx,
          kepsekSigWidthPx,
          kepsekSigOffsetX,
          kepsekSigOffsetY,
          kepsekBlockWidthPx
        )
      : Promise.resolve(''),
    showTtdGuru
      ? renderSigBox(
          `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
          signer.roleLabel,
          signer.name,
          signer.nip,
          guruSigInfo,
          stampOnGuru,
          guruSigSizePx,
          guruSigWidthPx,
          guruSigOffsetX,
          guruSigOffsetY,
          guruBlockWidthPx
        )
      : Promise.resolve(''),
  ]);

  let sigBlockHtml = '';
  if (showTtdKepsek || showTtdGuru) {
    if (sigPos.preset === 'kanan-kiri') {
      sigBlockHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse;">
          <tr>
            <td style="width:50%; vertical-align:top; padding-left:16px; border:none;">${guruBox}</td>
            <td style="width:50%; vertical-align:top; padding-left:18%; border:none;">${kepsekBox}</td>
          </tr>
        </table>
      `;
    } else if (sigPos.preset === 'kiri') {
      sigBlockHtml = `<div style="margin-top:26px; padding-left:16px;">${kepsekBox}<div style="margin-top:18px;">${guruBox}</div></div>`;
    } else if (sigPos.preset === 'tengah') {
      sigBlockHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse; text-align:center;">
          <tr>
            ${showTtdKepsek ? `<td style="vertical-align:top; text-align:center; border:none;">${kepsekBox}</td>` : ''}
            ${showTtdGuru ? `<td style="vertical-align:top; text-align:center; border:none;">${guruBox}</td>` : ''}
          </tr>
        </table>
      `;
    } else if (sigPos.preset === 'kanan') {
      sigBlockHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse;">
          <tr>
            <td style="border:none; padding:0;"></td>
            <td style="width:240px; vertical-align:top; border:none; padding:0;">
              ${kepsekBox}
              <div style="margin-top:18px;">${guruBox}</div>
            </td>
          </tr>
        </table>
      `;
    } else if (sigPos.preset === 'bebas') {
      if (forWord) {
        sigBlockHtml = buildWordFreeSigTableHtml([
          showTtdKepsek
            ? { xPct: sigPos.principalX, yPx: sigPos.principalY, html: kepsekBox }
            : { xPct: 0, yPx: 0, html: '' },
          showTtdGuru
            ? { xPct: sigPos.teacherX, yPx: sigPos.teacherY, html: guruBox }
            : { xPct: 0, yPx: 0, html: '' },
        ]);
      } else {
        const minH = Math.max(
          185,
          Math.max(sigPos.principalY, sigPos.teacherY) +
            Math.max(150, kepsekSigSizePx + 95, guruSigSizePx + 95, stampSizePx + 95)
        );
        sigBlockHtml = `
          <div style="position:relative; min-height:${minH}px; margin-top:24px;">
            ${
              showTtdKepsek
                ? `<div style="position:absolute; left:${sigPos.principalX}%; top:${sigPos.principalY}px; width:${kepsekBlockWidthPx}px;">${kepsekBox}</div>`
                : ''
            }
            ${
              showTtdGuru
                ? `<div style="position:absolute; left:${sigPos.teacherX}%; top:${sigPos.teacherY}px; width:${guruBlockWidthPx}px;">${guruBox}</div>`
                : ''
            }
          </div>
        `;
      }
    } else {
      sigBlockHtml = `
        <table data-layout-table="true" style="width:100%; margin-top:26px; border-collapse:collapse;">
          <tr>
            <td style="width:50%; vertical-align:top; padding-left:16px; border:none;">${kepsekBox}</td>
            <td style="width:50%; vertical-align:top; padding-left:18%; border:none;">${guruBox}</td>
          </tr>
        </table>
      `;
    }
  }

  const detectRepeatColCount = (hdrs: string[]) => {
    if (hdrs.length <= 8) return 0;
    const h3 = (hdrs[3] || '').toLowerCase();
    const h2 = (hdrs[2] || '').toLowerCase();
    const h1 = (hdrs[1] || '').toLowerCase();
    if (h3.includes('nama')) return 4;
    if (h2.includes('nama')) return 3;
    if (h1.includes('nama')) return 2;
    return Math.min(2, hdrs.length - 1);
  };

  const repeatCols = detectRepeatColCount(headers);
  const paperCfgForChunk = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;
  const pageWidthMmForChunk =
    orientation === 'landscape' ? paperCfgForChunk.heightMm : paperCfgForChunk.widthMm;
  const maxColsPerWordChunk = Math.max(
    8,
    Math.floor((pageWidthMmForChunk - 24 - (repeatCols >= 4 ? 76 : 45)) / 10.5)
  );

  const buildSingleTableHtml = (colIndices: number[], partLabel?: string) => {
    const subTh = colIndices
      .map(
        (ci) =>
          `<th style="border:1px solid #000000; background:#f1f5f9; padding:4px 5px; font-size:8pt; text-align:${
            ci === 0 ? 'center' : ci >= repeatCols ? 'center' : 'left'
          }; font-weight:bold;">${escapeHtml(headers[ci])}</th>`
      )
      .join('');
    const subBody =
      rows.length === 0
        ? `<tr><td colspan="${colIndices.length}" style="border:1px solid #000000; padding:12px; text-align:center; font-size:8.5pt;">Tidak ada data</td></tr>`
        : rows
            .map(
              (r) =>
                `<tr>${colIndices
                  .map(
                    (ci) =>
                      `<td style="border:1px solid #000000; padding:3px 5px; font-size:8pt; vertical-align:top; text-align:${
                        ci === 0 || ci >= repeatCols ? 'center' : 'left'
                      };">${escapeHtml(r[ci] ?? '')}</td>`
                  )
                  .join('')}</tr>`
            )
            .join('');
    const labelHtml = partLabel
      ? `<div style="font-size:9pt; font-weight:bold; margin:8px 0 6px 0; color:#1e293b;">${escapeHtml(
          partLabel
        )}</div>`
      : '';
    return `${labelHtml}<table class="report-data-table" data-repeat-cols="${repeatCols}" style="width:100%; border-collapse:collapse;"><thead><tr>${subTh}</tr></thead><tbody>${subBody}</tbody></table>`;
  };

  let tablesHtml = '';
  const dynamicCols = headers.map((_, idx) => idx).slice(repeatCols);
  if (forWord && repeatCols > 0 && dynamicCols.length > maxColsPerWordChunk) {
    const colGroups: number[][] = [];
    for (let i = 0; i < dynamicCols.length; i += maxColsPerWordChunk) {
      colGroups.push(dynamicCols.slice(i, i + maxColsPerWordChunk));
    }
    tablesHtml = colGroups
      .map((grp, gIdx) => {
        const fixedCols = Array.from({ length: repeatCols }, (_, i) => i);
        const br =
          gIdx > 0
            ? '<br clear="all" style="page-break-before:always; break-before:page;" />'
            : '';
        return `${br}${buildSingleTableHtml(
          [...fixedCols, ...grp],
          `Bagian ${gIdx + 1} dari ${colGroups.length} (Sambungan Kolom)`
        )}`;
      })
      .join('');
  } else {
    tablesHtml = buildSingleTableHtml(headers.map((_, idx) => idx));
  }

  const bodyInnerHtml = `
    ${kopHtml}
    <div data-doc-title="true" style="text-align:center; margin-bottom:14px;">
      <div style="font-size:12pt; font-weight:bold; text-transform:uppercase; text-decoration:underline;">${escapeHtml(
        title
      )}</div>
      ${subtitle ? `<div style="font-size:9pt; color:#334155; margin-top:4px;">${escapeHtml(subtitle)}</div>` : ''}
    </div>
    ${tablesHtml}
    <div data-sig-zone="true" class="print-avoid-break" style="break-inside:avoid; page-break-inside:avoid;">
      ${sigBlockHtml}
    </div>
  `;

  return `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(title)}</title>
<style>
  @page { size: ${forWord ? wordPageSize : `${resolvedCssPageSize} ${orientation}`}; mso-page-orientation: ${orientation}; margin: 12mm; }
  * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  body { font-family: ${bodyFontCss}; color: #000000; margin: 0; padding: 0; background: #ffffff; }
  h1, h2, h3, h4, p { margin: 0; padding: 0; }
  h2, h3 { break-after: avoid; page-break-after: avoid; }
  table { border-collapse: collapse; }
  table[data-layout-table="true"] td, table[data-layout-table="true"] th { border: none !important; background: transparent !important; }
  table.report-data-table { width: 100%; border-collapse: collapse; }
  table.report-data-table thead { display: table-header-group; }
  table.report-data-table tr { break-inside: avoid; page-break-inside: avoid; }
  table.report-data-table th, table.report-data-table td { border: 1px solid #000000; padding: 4px 6px; font-size: 8.5pt; }
  table.report-data-table th { background-color: #f1f5f9; font-weight: bold; }
</style>
</head>
<body>
  ${forWord ? bodyInnerHtml : `<div data-report-sheet="true">${bodyInnerHtml}</div>`}
</body>
</html>`;
}

export async function exportDatasetToWordDoc(options: {
  db: PortalDatabase;
  title: string;
  subtitle?: string;
  headers: string[];
  rows: (string | number)[][];
  filename: string;
  orientation?: PaperOrientation;
  paperSize?: PaperSizeId;
  cssPageSize?: string;
  fontFamily?: PrintFontFamily;
  showKop?: boolean;
  showTtdKepsek?: boolean;
  showTtdGuru?: boolean;
  overrideAccountId?: string;
}) {
  const html = await buildOfficialPrintHtml({ ...options, forWord: true });
  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = options.filename.endsWith('.doc')
    ? options.filename
    : `${options.filename}.doc`;
  a.click();
  URL.revokeObjectURL(url);
}

export async function printHtmlExactViaIframe(htmlContent: string) {
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  const win = iframe.contentWindow;
  const doc = win?.document;
  if (!doc || !win) {
    document.body.removeChild(iframe);
    return;
  }
  doc.open();
  doc.write(htmlContent);
  doc.close();

  const imgs = Array.from(doc.querySelectorAll('img'));
  await Promise.all(
    imgs.map((img) => {
      if (img.complete) return Promise.resolve();
      return new Promise<void>((res) => {
        img.onload = () => res();
        img.onerror = () => res();
        setTimeout(res, 1500);
      });
    })
  );

  const cleanup = () => {
    if (document.body.contains(iframe)) {
      document.body.removeChild(iframe);
    }
  };

  setTimeout(() => {
    win.onafterprint = () => setTimeout(cleanup, 300);
    win.focus();
    win.print();
    setTimeout(cleanup, 60000);
  }, 150);
}

type SheetFlowBlock =
  | {
      kind: 'atomic';
      el: HTMLElement;
      sectionLabel: string;
      isSignature?: boolean;
    }
  | {
      kind: 'pageBreak';
      sectionLabel: string;
      reason: string;
    }
  | {
      kind: 'table';
      headingEls: HTMLElement[];
      tableEl: HTMLTableElement;
      sectionLabel: string;
    };

async function waitForSandboxImages(container: HTMLElement) {
  const imgs = Array.from(container.querySelectorAll('img'));
  await Promise.all(
    imgs.map(async (img) => {
      if (!img.complete) {
        await new Promise<void>((res) => {
          img.onload = () => res();
          img.onerror = () => res();
          setTimeout(res, 1500);
        });
      }
      if (typeof img.decode === 'function') {
        await img.decode().catch(() => undefined);
      }
    })
  );
}

function detectTableRepeatColCount(table: HTMLTableElement): number {
  const attr = Number(table.getAttribute('data-repeat-cols') || '0');
  if (attr > 0) return attr;
  const ths = Array.from(table.querySelectorAll('thead tr:first-child th')) as HTMLElement[];
  if (ths.length <= 8) return 0;
  const h = (idx: number) => (ths[idx]?.textContent || '').trim().toLowerCase();
  if (h(3).includes('nama')) return 4;
  if (h(2).includes('nama')) return 3;
  if (h(1).includes('nama')) return 2;
  if (h(0) === 'no' || h(0) === 'rank') return Math.min(2, ths.length - 1);
  return 0;
}

function splitWideTableForPrint(table: HTMLTableElement, usableWidthPx: number) {
  const headerRow = table.querySelector('thead tr:first-child') as HTMLTableRowElement | null;
  if (!headerRow) return;
  const headerCells = Array.from(headerRow.children) as HTMLElement[];
  const totalCols = headerCells.length;
  if (totalCols <= 6) return;

  const repeatCols = detectTableRepeatColCount(table);
  if (repeatCols <= 0 || repeatCols >= totalCols - 1) {
    const ratio = Math.max(0.6, (usableWidthPx - 2) / table.scrollWidth);
    (table.style as CSSStyleDeclaration & { zoom?: string }).zoom = ratio.toFixed(4);
    return;
  }

  const colWidths = headerCells.map((th) => Math.max(18, th.getBoundingClientRect().width || th.offsetWidth || 32));
  const fixedWidth = colWidths.slice(0, repeatCols).reduce((s, w) => s + w, 0);
  const availDynamicWidth = usableWidthPx - fixedWidth - 8;

  if (availDynamicWidth <= 40) {
    const ratio = Math.max(0.65, (usableWidthPx - 2) / table.scrollWidth);
    (table.style as CSSStyleDeclaration & { zoom?: string }).zoom = ratio.toFixed(4);
    return;
  }

  const groups: number[][] = [];
  let curGroup: number[] = [];
  let curWidth = 0;

  for (let c = repeatCols; c < totalCols; c++) {
    const cw = colWidths[c];
    if (curGroup.length > 0 && curWidth + cw > availDynamicWidth) {
      groups.push(curGroup);
      curGroup = [c];
      curWidth = cw;
    } else {
      curGroup.push(c);
      curWidth += cw;
    }
  }
  if (curGroup.length > 0) {
    groups.push(curGroup);
  }

  if (groups.length <= 1) {
    if (table.scrollWidth > usableWidthPx) {
      const ratio = Math.max(0.72, (usableWidthPx - 2) / table.scrollWidth);
      (table.style as CSSStyleDeclaration & { zoom?: string }).zoom = ratio.toFixed(4);
    }
    return;
  }

  const fragment = document.createDocumentFragment();
  const fixedIndices = Array.from({ length: repeatCols }, (_, i) => i);
  const origTheadRows = Array.from(table.querySelectorAll('thead > tr')) as HTMLTableRowElement[];
  const origTbodyRows = Array.from(table.querySelectorAll('tbody > tr')) as HTMLTableRowElement[];

  groups.forEach((grp, gIdx) => {
    const keepCols = [...fixedIndices, ...grp];
    if (gIdx > 0) {
      const brMarker = document.createElement('div');
      brMarker.setAttribute('data-force-page-break', 'true');
      brMarker.setAttribute(
        'data-break-reason',
        `Sambungan kolom tabel masih berlanjut ke halaman selanjutnya (Bagian ${gIdx + 1} dari ${groups.length})`
      );
      fragment.appendChild(brMarker);
    }

    const partBadge = document.createElement('div');
    partBadge.setAttribute('data-split-part-label', 'true');
    partBadge.style.cssText =
      'font-size:8.5pt; font-weight:700; color:#1e293b; margin:2px 0 5px 0;';
    partBadge.textContent = `Bagian ${gIdx + 1} dari ${groups.length} (Sambungan Kolom Mendatar)`;
    fragment.appendChild(partBadge);

    const subTable = table.cloneNode(false) as HTMLTableElement;
    subTable.style.width = '100%';
    subTable.style.maxWidth = 'none';

    const subThead = document.createElement('thead');
    origTheadRows.forEach((tr) => {
      const newTr = tr.cloneNode(false) as HTMLTableRowElement;
      const cells = Array.from(tr.children) as HTMLElement[];
      if (cells.length === totalCols) {
        keepCols.forEach((ci) => newTr.appendChild(cells[ci].cloneNode(true)));
      } else {
        cells.forEach((cell) => {
          const cloneCell = cell.cloneNode(true) as HTMLElement;
          if (cloneCell.hasAttribute('colspan')) {
            cloneCell.setAttribute('colspan', String(keepCols.length));
          }
          newTr.appendChild(cloneCell);
        });
      }
      subThead.appendChild(newTr);
    });
    subTable.appendChild(subThead);

    const subTbody = document.createElement('tbody');
    origTbodyRows.forEach((tr) => {
      const newTr = tr.cloneNode(false) as HTMLTableRowElement;
      const cells = Array.from(tr.children) as HTMLElement[];
      if (cells.length === totalCols) {
        keepCols.forEach((ci) => newTr.appendChild(cells[ci].cloneNode(true)));
      } else {
        cells.forEach((cell) => {
          const cloneCell = cell.cloneNode(true) as HTMLElement;
          if (cloneCell.hasAttribute('colspan')) {
            cloneCell.setAttribute('colspan', String(keepCols.length));
          }
          newTr.appendChild(cloneCell);
        });
      }
      subTbody.appendChild(newTr);
    });
    subTable.appendChild(subTbody);
    fragment.appendChild(subTable);
  });

  table.replaceWith(fragment);
}

function fitTableHorizontallyForPrint(table: HTMLTableElement, usableWidthPx: number) {
  const customWidthPct = table.getAttribute('data-custom-width-pct');
  table.style.width = customWidthPct ? `${customWidthPct}%` : '100%';
  table.style.maxWidth = 'none';
  if (table.scrollWidth <= usableWidthPx) return;

  // Pass 1: relax nowrap on descriptive / wider cells (unless explicitly marked data-nowrap="true" and short)
  const cells = Array.from(table.querySelectorAll('th, td')) as HTMLElement[];
  cells.forEach((cell) => {
    const txt = (cell.textContent || '').trim();
    const isShortCode = cell.getAttribute('data-nowrap') === 'true' && txt.length <= 16;
    if (!isShortCode && cell.style.whiteSpace === 'nowrap' && (/\s/.test(txt) || txt.length > 10)) {
      cell.style.whiteSpace = 'normal';
      cell.style.wordBreak = 'normal';
      cell.style.overflowWrap = 'break-word';
    }
  });

  if (table.scrollWidth <= usableWidthPx) return;

  // Pass 2: small horizontal excess (<=14%) fits crisply on 1 page; larger overflow splits cleanly across pages
  if (table.scrollWidth <= usableWidthPx * 1.14) {
    const ratio = Math.max(0.86, (usableWidthPx - 2) / table.scrollWidth);
    (table.style as CSSStyleDeclaration & { zoom?: string }).zoom = ratio.toFixed(4);
    return;
  }

  splitWideTableForPrint(table, usableWidthPx);
}

function convertChartGridsForPrint(sheetEl: HTMLElement) {
  const grids = Array.from(sheetEl.querySelectorAll('[data-chart-grid="true"]')) as HTMLElement[];
  grids.forEach((grid) => {
    const cols = Math.max(1, Number(grid.getAttribute('data-chart-cols') || '2'));
    const cards = Array.from(grid.querySelectorAll('[data-chart-card="true"]')) as HTMLElement[];
    const rowsWrapper = document.createElement('div');

    for (let i = 0; i < cards.length; i += cols) {
      const rowTable = document.createElement('table');
      rowTable.setAttribute('data-layout-table', 'true');
      rowTable.setAttribute('data-chart-row', 'true');
      rowTable.style.width = '100%';
      rowTable.style.borderCollapse = 'separate';
      rowTable.style.borderSpacing = '8px';
      rowTable.style.marginBottom = '6px';
      rowTable.style.tableLayout = 'fixed';

      const tbody = document.createElement('tbody');
      const tr = document.createElement('tr');
      for (let c = 0; c < cols; c++) {
        const td = document.createElement('td');
        td.style.width = `${Math.floor(100 / cols)}%`;
        td.style.verticalAlign = 'top';
        td.style.border = 'none';
        td.style.padding = '0';
        const card = cards[i + c];
        if (card) {
          card.style.height = '100%';
          td.appendChild(card);
        }
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
      rowTable.appendChild(tbody);
      rowsWrapper.appendChild(rowTable);
    }

    grid.replaceWith(rowsWrapper);
  });
}

function extractSheetFlowBlocks(sheetEl: HTMLElement): {
  sheetTitle: string;
  blocks: SheetFlowBlock[];
} {
  const h2El = sheetEl.querySelector('h2') || sheetEl.querySelector('[data-doc-title="true"] > div');
  const sheetTitle = (h2El?.textContent || 'Laporan Resmi').trim();

  const blocks: SheetFlowBlock[] = [];
  let pendingHeadings: HTMLElement[] = [];
  let currentSectionLabel = '';

  const flushPendingHeadings = () => {
    pendingHeadings.forEach((h) => {
      blocks.push({ kind: 'atomic', el: h, sectionLabel: currentSectionLabel });
    });
    pendingHeadings = [];
  };

  const walk = (parent: HTMLElement) => {
    const children = Array.from(parent.children) as HTMLElement[];
    for (const child of children) {
      if (child.getAttribute('data-export-ignore') === 'true') continue;

      if (child.getAttribute('data-kop-wrapper') === 'true') {
        flushPendingHeadings();
        blocks.push({ kind: 'atomic', el: child, sectionLabel: '' });
        continue;
      }

      if (child.getAttribute('data-doc-title') === 'true') {
        flushPendingHeadings();
        blocks.push({ kind: 'atomic', el: child, sectionLabel: '' });
        continue;
      }

      if (
        child.getAttribute('data-sig-zone') === 'true' ||
        child.classList.contains('print-avoid-break') ||
        Boolean(child.querySelector('[data-sig-canvas="true"]'))
      ) {
        flushPendingHeadings();
        blocks.push({
          kind: 'atomic',
          el: child,
          sectionLabel: 'Pengesahan',
          isSignature: true,
        });
        continue;
      }

      if (child.getAttribute('data-chart-row') === 'true') {
        flushPendingHeadings();
        blocks.push({
          kind: 'atomic',
          el: child,
          sectionLabel: currentSectionLabel || 'Grafik & Diagram',
        });
        continue;
      }

      if (child.getAttribute('data-force-page-break') === 'true') {
        flushPendingHeadings();
        blocks.push({
          kind: 'pageBreak',
          sectionLabel: currentSectionLabel,
          reason:
            child.getAttribute('data-break-reason') ||
            'Data laporan masih menyambung ke halaman berikutnya...',
        });
        continue;
      }

      if (child.getAttribute('data-split-part-label') === 'true') {
        pendingHeadings.push(child);
        continue;
      }

      if (child.tagName === 'H3') {
        currentSectionLabel = (child.textContent || '').trim();
        pendingHeadings.push(child);
        continue;
      }

      if (child.tagName === 'TABLE') {
        const tbl = child as HTMLTableElement;
        if (tbl.classList.contains('report-data-table')) {
          const headings = pendingHeadings;
          pendingHeadings = [];
          const hText = headings
            .map((h) => (h.textContent || '').trim())
            .filter(Boolean)
            .join(' · ');
          const secLabel = hText || currentSectionLabel;
          blocks.push({
            kind: 'table',
            headingEls: headings,
            tableEl: tbl,
            sectionLabel: secLabel,
          });
        } else if (tbl.getAttribute('data-layout-table') === 'true') {
          const h3Inside = tbl.querySelector('h3');
          if (h3Inside) {
            currentSectionLabel = (h3Inside.textContent || '').trim();
            pendingHeadings.push(tbl);
          } else {
            flushPendingHeadings();
            blocks.push({ kind: 'atomic', el: tbl, sectionLabel: currentSectionLabel });
          }
        } else {
          flushPendingHeadings();
          blocks.push({ kind: 'atomic', el: tbl, sectionLabel: currentSectionLabel });
        }
        continue;
      }

      const hasNestedSplittables = Boolean(
        child.querySelector(
          'table.report-data-table, [data-chart-row="true"], [data-sig-zone="true"], [data-force-page-break="true"], .print-avoid-break'
        )
      );
      if (hasNestedSplittables) {
        walk(child);
      } else {
        flushPendingHeadings();
        blocks.push({ kind: 'atomic', el: child, sectionLabel: currentSectionLabel });
      }
    }
  };

  walk(sheetEl);
  flushPendingHeadings();

  return { sheetTitle, blocks };
}

function buildContinuationHeaderEl(sheetTitle: string, sectionLabel: string): HTMLElement {
  const header = document.createElement('div');
  header.setAttribute('data-contd-header', 'true');
  header.style.cssText =
    'border-bottom:1.5px solid #334155; padding-bottom:5px; margin-bottom:10px; display:flex; justify-content:space-between; align-items:baseline; gap:12px;';
  const cleanSection = sectionLabel && sectionLabel !== sheetTitle ? ` · ${sectionLabel}` : '';
  header.innerHTML = `
    <div>
      <div style="font-size:9pt; font-weight:700; text-transform:uppercase; color:#0f172a;">
        LANJUTAN — ${escapeHtml(sheetTitle)}${escapeHtml(cleanSection)}
      </div>
      <div style="font-size:7.5pt; font-style:italic; color:#475569; margin-top:1px;">
        Sambungan data dari halaman sebelumnya (masih menyambung)
      </div>
    </div>
    <div data-page-counter="true" style="font-size:8pt; font-weight:600; color:#334155; white-space:nowrap;"></div>
  `;
  return header;
}

function buildContinuationFooterEl(reason: string): HTMLElement {
  const footer = document.createElement('div');
  footer.setAttribute('data-contd-footer', 'true');
  footer.style.cssText =
    'margin-top:8px; padding-top:5px; border-top:1px dashed #64748b; display:flex; justify-content:space-between; align-items:center; gap:12px; font-size:7.5pt; font-style:italic; color:#334155;';
  footer.innerHTML = `
    <span>Catatan: ${escapeHtml(reason)}</span>
    <span data-page-counter="true" style="font-weight:600; font-style:normal; white-space:nowrap;"></span>
  `;
  return footer;
}

async function paginateSheetsIntoPrintHtml(options: {
  sourceRoot: HTMLElement;
  title: string;
  orientation: PaperOrientation;
  paperSize: PaperSizeId;
  cssPageSize: string;
  fontFamily: PrintFontFamily;
}): Promise<string> {
  const paperCfg = PAPER_SIZE_CONFIG[options.paperSize] || PAPER_SIZE_CONFIG.A4;
  const MM_TO_PX = 96 / 25.4;
  const FOOTER_RESERVE_PX = 30;
  const bodyFontCss = getPrintFontCss(options.fontFamily);

  const getDimsForOrientation = (orient: PaperOrientation) => {
    const pageWmm = orient === 'landscape' ? paperCfg.heightMm : paperCfg.widthMm;
    const pageHmm = orient === 'landscape' ? paperCfg.widthMm : paperCfg.heightMm;
    const usableWpx = Math.floor((pageWmm - 24) * MM_TO_PX);
    const usableHpx = Math.floor((pageHmm - 24) * MM_TO_PX);
    const safeHpx = Math.floor(usableHpx * 0.97);
    return { usableWidthPx: usableWpx, safePageHeightPx: safeHpx };
  };

  const defaultDims = getDimsForOrientation(options.orientation);

  const sharedPrintCss = `
    @page { size: ${options.cssPageSize} ${options.orientation}; margin: 12mm; }
    @page page_portrait { size: ${options.cssPageSize} portrait; margin: 12mm; }
    @page page_landscape { size: ${options.cssPageSize} landscape; margin: 12mm; }
    * { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    html, body { margin: 0; padding: 0; background: #ffffff; color: #000000; font-family: ${bodyFontCss}; }
    h1, h2, h3, h4, p { margin: 0; padding: 0; }
    h2, h3 { break-after: avoid; page-break-after: avoid; }
    table { border-collapse: collapse; }
    table[data-layout-table="true"] td, table[data-layout-table="true"] th { border: none !important; background: transparent !important; }
    table.report-data-table { width: 100%; border-collapse: collapse; table-layout: auto; }
    table.report-data-table thead { display: table-header-group; }
    table.report-data-table tr { break-inside: avoid; page-break-inside: avoid; }
    table.report-data-table th, table.report-data-table td { border: 1px solid #000000; vertical-align: middle; line-height: 1.3; word-break: normal; overflow-wrap: break-word; }
    table.report-data-table th { background-color: #f1f5f9; font-weight: bold; line-height: 1.22; }
    table.report-data-table th[data-nowrap="true"], table.report-data-table td[data-nowrap="true"] { white-space: nowrap !important; }
    [data-sig-zone="true"] { break-inside: avoid; page-break-inside: avoid; }
    [data-print-page="true"] { width: 100%; background: #ffffff; color: #000000; }
    [data-print-page="true"][data-orientation="portrait"] { page: page_portrait; }
    [data-print-page="true"][data-orientation="landscape"] { page: page_landscape; }
    [data-print-page-break="true"] { break-before: page; page-break-before: always; }
  `;

  // Offscreen sandbox at exact printable width for 1:1 DOM height measurement
  const sandbox = document.createElement('div');
  sandbox.style.position = 'fixed';
  sandbox.style.left = '-99999px';
  sandbox.style.top = '0';
  sandbox.style.width = `${defaultDims.usableWidthPx}px`;
  sandbox.style.visibility = 'hidden';
  sandbox.style.pointerEvents = 'none';
  sandbox.style.background = '#ffffff';
  sandbox.style.color = '#000000';
  sandbox.style.fontFamily = bodyFontCss;

  const sandboxStyle = document.createElement('style');
  sandboxStyle.textContent = sharedPrintCss;
  sandbox.appendChild(sandboxStyle);

  const sourceClone = options.sourceRoot.cloneNode(true) as HTMLElement;
  sourceClone.querySelectorAll('[data-export-ignore="true"], [data-word-only="true"]').forEach((el) => el.remove());

  const measureStage = document.createElement('div');
  measureStage.style.width = `${defaultDims.usableWidthPx}px`;
  measureStage.appendChild(sourceClone);
  sandbox.appendChild(measureStage);

  const outputStage = document.createElement('div');
  outputStage.style.width = `${defaultDims.usableWidthPx}px`;
  sandbox.appendChild(outputStage);

  document.body.appendChild(sandbox);

  try {
    await waitForSandboxImages(measureStage);

    const rawSheets = Array.from(
      sourceClone.querySelectorAll('[data-report-sheet="true"]')
    ) as HTMLElement[];
    const sheetElements = rawSheets.length > 0 ? rawSheets : [sourceClone];

    const allPageHtmls: string[] = [];

    for (const sheetEl of sheetElements) {
      const sheetOrientAttr = sheetEl.getAttribute('data-orientation');
      const sheetOrientation: PaperOrientation =
        sheetOrientAttr === 'portrait' || sheetOrientAttr === 'landscape'
          ? sheetOrientAttr
          : options.orientation;
      const { usableWidthPx, safePageHeightPx } = getDimsForOrientation(sheetOrientation);

      sandbox.style.width = `${usableWidthPx}px`;
      measureStage.style.width = `${usableWidthPx}px`;
      outputStage.style.width = `${usableWidthPx}px`;

      sheetEl.style.width = `${usableWidthPx}px`;
      sheetEl.style.minWidth = '0';
      sheetEl.style.maxWidth = 'none';
      sheetEl.style.padding = '0';
      sheetEl.style.margin = '0';
      sheetEl.style.border = 'none';
      sheetEl.style.boxShadow = 'none';

      if (sheetEl.getAttribute('data-cover-sheet') === 'true') {
        const pageHmm =
          sheetOrientation === 'landscape' ? paperCfg.widthMm : paperCfg.heightMm;
        const fullPageHeightPx = Math.floor((pageHmm - 24) * MM_TO_PX);
        sheetEl.style.minHeight = `${fullPageHeightPx}px`;
        sheetEl.style.height = `${fullPageHeightPx}px`;
        sheetEl.style.overflow = 'hidden';

        const coverPageEl = document.createElement('div');
        coverPageEl.setAttribute('data-print-page', 'true');
        coverPageEl.setAttribute('data-orientation', sheetOrientation);
        if (allPageHtmls.length > 0) {
          coverPageEl.setAttribute('data-print-page-break', 'true');
        }
        coverPageEl.style.width = `${usableWidthPx}px`;
        coverPageEl.style.height = `${fullPageHeightPx}px`;
        coverPageEl.style.background = '#ffffff';
        coverPageEl.style.color = '#000000';
        coverPageEl.style.fontFamily = bodyFontCss;
        coverPageEl.appendChild(sheetEl.cloneNode(true));
        allPageHtmls.push(coverPageEl.outerHTML);
        continue;
      }

      convertChartGridsForPrint(sheetEl);
      Array.from(sheetEl.querySelectorAll('table.report-data-table')).forEach((tbl) => {
        fitTableHorizontallyForPrint(tbl as HTMLTableElement, usableWidthPx);
      });

      const { sheetTitle, blocks } = extractSheetFlowBlocks(sheetEl);
      const sheetPages: { pageEl: HTMLElement; bodyEl: HTMLElement }[] = [];

      const createPage = (isContinuation: boolean, sectionLabel: string) => {
        const pageEl = document.createElement('div');
        pageEl.setAttribute('data-print-page', 'true');
        pageEl.setAttribute('data-orientation', sheetOrientation);
        pageEl.style.width = `${usableWidthPx}px`;
        pageEl.style.display = 'flow-root';
        pageEl.style.background = '#ffffff';
        pageEl.style.color = '#000000';
        pageEl.style.fontFamily = bodyFontCss;

        if (isContinuation) {
          pageEl.appendChild(buildContinuationHeaderEl(sheetTitle, sectionLabel));
        }

        const bodyEl = document.createElement('div');
        bodyEl.style.display = 'flow-root';
        pageEl.appendChild(bodyEl);
        outputStage.appendChild(pageEl);

        const entry = { pageEl, bodyEl };
        sheetPages.push(entry);
        return entry;
      };

      const finalizePageWithContinuation = (
        pageEntry: { pageEl: HTMLElement; bodyEl: HTMLElement },
        reason: string
      ) => {
        pageEntry.pageEl.appendChild(buildContinuationFooterEl(reason));
      };

      let currentPage = createPage(false, '');

      for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
        const block = blocks[bIdx];
        const isLastBlock = bIdx === blocks.length - 1;

        if (block.kind === 'pageBreak') {
          if (currentPage.bodyEl.children.length > 0) {
            finalizePageWithContinuation(currentPage, block.reason);
            currentPage = createPage(true, block.sectionLabel);
          }
          continue;
        }

        if (block.kind === 'atomic') {
          const cloneNode = block.el.cloneNode(true) as HTMLElement;
          currentPage.bodyEl.appendChild(cloneNode);
          let heightPx = currentPage.pageEl.getBoundingClientRect().height;
          const limitPx = isLastBlock ? safePageHeightPx : safePageHeightPx - FOOTER_RESERVE_PX;

          if (block.isSignature && heightPx > limitPx && currentPage.bodyEl.children.length > 1) {
            // Try compacting top spacing slightly first so signature stays on same page if it nearly fits
            cloneNode.style.marginTop = '8px';
            cloneNode.style.paddingTop = '2px';
            heightPx = currentPage.pageEl.getBoundingClientRect().height;
            if (heightPx > limitPx) {
              const prevTables = Array.from(
                currentPage.bodyEl.querySelectorAll('table.report-data-table')
              ) as HTMLTableElement[];
              const lastTbl = prevTables[prevTables.length - 1];
              if (lastTbl) {
                lastTbl.querySelectorAll('th, td').forEach((cell) => {
                  const htmlCell = cell as HTMLElement;
                  htmlCell.style.paddingTop = '2px';
                  htmlCell.style.paddingBottom = '2px';
                });
                heightPx = currentPage.pageEl.getBoundingClientRect().height;
              }
            }
          }

          if (heightPx > limitPx && currentPage.bodyEl.children.length > 1) {
            currentPage.bodyEl.removeChild(cloneNode);
            const prevPage = currentPage;
            let pulledRowsWithSignature = false;

            const nextPage = createPage(true, block.sectionLabel);
            nextPage.bodyEl.appendChild(cloneNode);

            // Prevent orphan signature: if previous page ended with a data table (>= 3 rows),
            // pull the last 2 (or 1) rows onto the signature page with repeated <thead>.
            if (block.isSignature) {
              const prevTables = Array.from(
                prevPage.bodyEl.querySelectorAll('table.report-data-table')
              ) as HTMLTableElement[];
              const lastTable = prevTables[prevTables.length - 1];
              const lastTbody = lastTable?.querySelector('tbody');
              const prevRows = lastTbody
                ? (Array.from(lastTbody.children).filter(
                    (el) => el.tagName === 'TR'
                  ) as HTMLTableRowElement[])
                : [];

              if (lastTable && lastTbody && prevRows.length >= 3) {
                const tryCounts = prevRows.length >= 5 ? [2, 1] : [1];
                for (const pullCount of tryCounts) {
                  const pulled = prevRows.slice(prevRows.length - pullCount);
                  const carryTable = lastTable.cloneNode(false) as HTMLTableElement;
                  const origThead = lastTable.querySelector('thead');
                  if (origThead) {
                    carryTable.appendChild(origThead.cloneNode(true));
                  }
                  const carryTbody = document.createElement('tbody');
                  pulled.forEach((tr) => {
                    lastTbody.removeChild(tr);
                    carryTbody.appendChild(tr);
                  });
                  carryTable.appendChild(carryTbody);
                  nextPage.bodyEl.insertBefore(carryTable, cloneNode);

                  const combinedHeight = nextPage.pageEl.getBoundingClientRect().height;
                  if (combinedHeight <= limitPx) {
                    pulledRowsWithSignature = true;
                    break;
                  }
                  // Revert and try smaller pullCount if even 2 rows + sig overflowed
                  nextPage.bodyEl.removeChild(carryTable);
                  pulled.forEach((tr) => lastTbody.appendChild(tr));
                }
              }
            }

            finalizePageWithContinuation(
              prevPage,
              block.isSignature
                ? pulledRowsWithSignature
                  ? 'Data tabel & pengesahan masih menyambung ke halaman berikutnya...'
                  : 'Pengesahan / tanda tangan menyambung ke halaman berikutnya...'
                : 'Data laporan masih menyambung ke halaman berikutnya...'
            );
            currentPage = nextPage;
          }
          continue;
        }

        // Table block (splittable across pages with repeated <thead> + continuation note)
        const tableTestWrap = document.createElement('div');
        block.headingEls.forEach((h) => tableTestWrap.appendChild(h.cloneNode(true)));
        tableTestWrap.appendChild(block.tableEl.cloneNode(true));
        currentPage.bodyEl.appendChild(tableTestWrap);

        const wholeHeight = currentPage.pageEl.getBoundingClientRect().height;
        const wholeLimit = isLastBlock ? safePageHeightPx : safePageHeightPx - FOOTER_RESERVE_PX;
        if (wholeHeight <= wholeLimit) {
          continue;
        }
        currentPage.bodyEl.removeChild(tableTestWrap);

        const createTableShell = () => {
          const tblShell = block.tableEl.cloneNode(false) as HTMLTableElement;
          const origThead = block.tableEl.querySelector('thead');
          if (origThead) {
            tblShell.appendChild(origThead.cloneNode(true));
          }
          const tbody = document.createElement('tbody');
          tblShell.appendChild(tbody);
          return { tblShell, tbody };
        };

        const allRows = Array.from(block.tableEl.querySelectorAll('tbody > tr')) as HTMLTableRowElement[];
        if (allRows.length === 0) {
          currentPage.bodyEl.appendChild(tableTestWrap);
          continue;
        }

        // Check whether at least heading + thead + first row fit on currentPage
        let headingAttachedOnFirstChunk = false;
        const firstProbeWrap = document.createElement('div');
        block.headingEls.forEach((h) => firstProbeWrap.appendChild(h.cloneNode(true)));
        const firstProbeShell = createTableShell();
        firstProbeShell.tbody.appendChild(allRows[0].cloneNode(true));
        firstProbeWrap.appendChild(firstProbeShell.tblShell);
        currentPage.bodyEl.appendChild(firstProbeWrap);
        const probeHeight = currentPage.pageEl.getBoundingClientRect().height;
        currentPage.bodyEl.removeChild(firstProbeWrap);

        if (probeHeight > safePageHeightPx - FOOTER_RESERVE_PX && currentPage.bodyEl.children.length > 0) {
          finalizePageWithContinuation(
            currentPage,
            'Data tabel masih menyambung ke halaman berikutnya...'
          );
          currentPage = createPage(true, block.sectionLabel);
        }

        let activeSectionWrap = document.createElement('div');
        if (!headingAttachedOnFirstChunk) {
          block.headingEls.forEach((h) => activeSectionWrap.appendChild(h.cloneNode(true)));
          headingAttachedOnFirstChunk = true;
        }
        let activeShell = createTableShell();
        activeSectionWrap.appendChild(activeShell.tblShell);
        currentPage.bodyEl.appendChild(activeSectionWrap);

        for (let rIdx = 0; rIdx < allRows.length; rIdx++) {
          const clonedRow = allRows[rIdx].cloneNode(true) as HTMLTableRowElement;
          activeShell.tbody.appendChild(clonedRow);
          const hasMoreRows = rIdx < allRows.length - 1;
          const limitPx =
            !hasMoreRows && isLastBlock ? safePageHeightPx : safePageHeightPx - FOOTER_RESERVE_PX;
          const hAfterRow = currentPage.pageEl.getBoundingClientRect().height;

          if (hAfterRow > limitPx && activeShell.tbody.children.length > 1) {
            activeShell.tbody.removeChild(clonedRow);
            finalizePageWithContinuation(
              currentPage,
              'Data tabel masih menyambung ke halaman berikutnya...'
            );
            currentPage = createPage(true, block.sectionLabel);
            activeSectionWrap = document.createElement('div');
            activeShell = createTableShell();
            activeSectionWrap.appendChild(activeShell.tblShell);
            currentPage.bodyEl.appendChild(activeSectionWrap);
            activeShell.tbody.appendChild(clonedRow);
          }
        }
      }

      const totalPagesForSheet = sheetPages.length;
      sheetPages.forEach((p, idx) => {
        if (totalPagesForSheet > 1) {
          const counterText = `Halaman ${idx + 1} dari ${totalPagesForSheet}`;
          p.pageEl.querySelectorAll('[data-page-counter="true"]').forEach((el) => {
            el.textContent = counterText;
          });
        }
        if (allPageHtmls.length > 0) {
          p.pageEl.setAttribute('data-print-page-break', 'true');
        }
        allPageHtmls.push(p.pageEl.outerHTML);
      });
    }

    return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>${escapeHtml(options.title)}</title>
<style>${sharedPrintCss}</style>
</head>
<body>${allPageHtmls.join('')}</body>
</html>`;
  } finally {
    if (document.body.contains(sandbox)) {
      document.body.removeChild(sandbox);
    }
  }
}

export async function printPreviewDomExact(options: {
  previewElement: HTMLElement;
  title: string;
  orientation: PaperOrientation;
  paperSize: PaperSizeId;
  cssPageSize: string;
  fontFamily: PrintFontFamily;
}) {
  const html = await paginateSheetsIntoPrintHtml({
    sourceRoot: options.previewElement,
    title: options.title,
    orientation: options.orientation,
    paperSize: options.paperSize,
    cssPageSize: options.cssPageSize,
    fontFamily: options.fontFamily,
  });
  await printHtmlExactViaIframe(html);
}

export async function printDatasetExact(options: {
  db: PortalDatabase;
  title: string;
  subtitle?: string;
  headers: string[];
  rows: (string | number)[][];
  orientation?: PaperOrientation;
  paperSize?: PaperSizeId;
  cssPageSize?: string;
  fontFamily?: PrintFontFamily;
}) {
  const orientation = options.orientation || 'landscape';
  const paperSize = options.paperSize || 'A4';
  const paperCfg = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;
  const cssPageSize = options.cssPageSize || paperCfg.cssPageSize;
  const fontFamily = options.fontFamily || 'Times New Roman';

  const rawHtml = await buildOfficialPrintHtml({
    ...options,
    orientation,
    paperSize,
    cssPageSize,
    fontFamily,
    forWord: false,
  });

  const parsed = new DOMParser().parseFromString(rawHtml, 'text/html');
  const paginatedHtml = await paginateSheetsIntoPrintHtml({
    sourceRoot: parsed.body,
    title: options.title,
    orientation,
    paperSize,
    cssPageSize,
    fontFamily,
  });
  await printHtmlExactViaIframe(paginatedHtml);
}

export async function exportDatasetToPdf(options: {
  db: PortalDatabase;
  title: string;
  subtitle?: string;
  headers: string[];
  rows: (string | number)[][];
  filename: string;
  orientation?: PaperOrientation;
  paperSize?: PaperSizeId;
  fontFamily?: PrintFontFamily;
  overrideAccountId?: string;
}) {
  const {
    db,
    title,
    subtitle = '',
    headers,
    rows,
    filename,
    orientation = 'landscape',
    paperSize = 'A4',
    fontFamily = 'Times New Roman',
    overrideAccountId,
  } = options;

  const { settings } = db;
  const signer = resolveActiveSigner(db, overrideAccountId);
  const sigPos = settings.signaturePosition;
  const paperCfg = PAPER_SIZE_CONFIG[paperSize] || PAPER_SIZE_CONFIG.A4;

  const doc = new jsPDF({
    orientation,
    unit: 'mm',
    format: paperCfg.jsPdfFormat,
  });

  const pdfFont =
    fontFamily === 'Times New Roman' || fontFamily === 'Georgia'
      ? 'times'
      : 'helvetica';
  doc.setFont(pdfFont, 'normal');

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 12;
  let cursorY = 12;

  const showSigImage = settings.reportPrintPreferences?.showSignatureImage ?? true;
  const principalStampImage = resolvePrincipalStampImage(db);

  const [leftLogoInfo, rightLogoInfo, kepsekSigInfo, guruSigInfo, stampInfo] =
    await Promise.all([
      imageUrlToPngWithMeta(settings.kopSurat.logoLeft),
      imageUrlToPngWithMeta(settings.kopSurat.logoRight),
      showSigImage ? imageUrlToPngWithMeta(settings.principalSignatureImage) : Promise.resolve(null),
      showSigImage ? imageUrlToPngWithMeta(signer.signatureImage) : Promise.resolve(null),
      sigPos.showStamp ? imageUrlToPngWithMeta(principalStampImage) : Promise.resolve(null),
    ]);

  // Kop Surat
  cursorY = drawPdfKopSurat({
    doc,
    kop: settings.kopSurat,
    leftLogoPng: leftLogoInfo,
    rightLogoPng: rightLogoInfo,
    marginX,
    startY: cursorY,
    fallbackFont: pdfFont,
  });

  const centerX = pageWidth / 2;
  const upperTitle = title.toUpperCase();
  // Title
  doc.setFont(pdfFont, 'bold');
  doc.setFontSize(12);
  doc.text(upperTitle, centerX, cursorY, { align: 'center' });
  const titleW = doc.getTextWidth(upperTitle);
  doc.setLineWidth(0.35);
  doc.line(centerX - titleW / 2, cursorY + 1, centerX + titleW / 2, cursorY + 1);
  cursorY += 5.5;
  if (subtitle) {
    doc.setFont(pdfFont, 'normal');
    doc.setFontSize(9);
    doc.text(subtitle, centerX, cursorY, { align: 'center' });
    cursorY += 6;
  }

  const detectPdfRepeatCols = () => {
    if (headers.length <= 8) return undefined;
    const h3 = (headers[3] || '').toLowerCase();
    const h2 = (headers[2] || '').toLowerCase();
    const h1 = (headers[1] || '').toLowerCase();
    if (h3.includes('nama')) return [0, 1, 2, 3];
    if (h2.includes('nama')) return [0, 1, 2];
    if (h1.includes('nama')) return [0, 1];
    return [0, 1];
  };

  autoTable(doc, {
    startY: cursorY,
    margin: { left: marginX, right: marginX, top: 14, bottom: 14 },
    horizontalPageBreak: headers.length > 8,
    horizontalPageBreakRepeat: detectPdfRepeatCols(),
    styles: {
      font: pdfFont,
      fontSize: headers.length > 10 ? 7 : 8,
      textColor: 0,
      cellPadding: 1.5,
      lineColor: [0, 0, 0],
      lineWidth: 0.2,
    },
    headStyles: {
      fillColor: [241, 245, 249],
      textColor: 0,
      fontStyle: 'bold',
      lineColor: [0, 0, 0],
      lineWidth: 0.2,
    },
    head: [headers],
    body: rows.length === 0 ? [headers.map(() => '-')] : rows,
  });

  cursorY = (doc as unknown as { lastAutoTable: { finalY: number } }).lastAutoTable.finalY + 6;

  const PX_TO_MM = 0.264583;
  const kepsekSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.principalSignatureSize ?? sigPos.signatureSize ?? 60)
  );
  const kepsekSigWidthPx =
    sigPos.principalSignatureWidth && sigPos.principalSignatureWidth > 0
      ? Math.max(20, Math.min(480, sigPos.principalSignatureWidth))
      : undefined;
  const guruSigSizePx = Math.max(
    16,
    Math.min(320, sigPos.teacherSignatureSize ?? sigPos.signatureSize ?? 60)
  );
  const guruSigWidthPx =
    sigPos.teacherSignatureWidth && sigPos.teacherSignatureWidth > 0
      ? Math.max(20, Math.min(480, sigPos.teacherSignatureWidth))
      : undefined;
  const stampSizePx = Math.max(20, Math.min(320, sigPos.stampSize ?? 70));
  const stampWidthPx =
    sigPos.stampWidth && sigPos.stampWidth > 0
      ? Math.max(20, Math.min(360, sigPos.stampWidth))
      : stampSizePx;
  const stampMm = Number((stampSizePx * PX_TO_MM).toFixed(2));
  const stampWidthMm = Number((stampWidthPx * PX_TO_MM).toFixed(2));
  const kepsekSigOffsetX = sigPos.principalSigOffsetX ?? 0;
  const kepsekSigOffsetY = sigPos.principalSigOffsetY ?? 0;
  const guruSigOffsetX = sigPos.teacherSigOffsetX ?? 0;
  const guruSigOffsetY = sigPos.teacherSigOffsetY ?? 0;
  const stampOffsetX = sigPos.stampOffsetX ?? 0;
  const stampOffsetY = sigPos.stampOffsetY ?? 0;

  const neededSigDepthMm = Math.max(
    32,
    Math.ceil(16 + Math.max(kepsekSigSizePx, guruSigSizePx) * PX_TO_MM * 0.5 + 2)
  );
  const totalDatasetSigMm =
    sigPos.preset === 'kiri' || sigPos.preset === 'kanan'
      ? 35 + neededSigDepthMm
      : neededSigDepthMm;
  if (cursorY + totalDatasetSigMm > pageHeight - 8) {
    if (cursorY - 2 + totalDatasetSigMm <= pageHeight - 8) {
      cursorY -= 2;
    } else {
      doc.addPage(paperCfg.jsPdfFormat, orientation);
      cursorY = 16;
    }
  }

  const drawPdfSigBlock = (
    xMm: number,
    yMm: number,
    topLabel: string,
    roleTitle: string,
    personName: string,
    personNip: string,
    sigInfo: PngImageInfo | null,
    withStamp: boolean,
    sigPx: number,
    sigWidthPx: number | undefined,
    sigOffsetX: number,
    sigOffsetY: number
  ) => {
    const sigBoxH = Number((sigPx * PX_TO_MM).toFixed(2));
    const sigMaxW = Number((sigBoxH * 2.85).toFixed(2));
    doc.setFont(pdfFont, 'normal');
    doc.setFontSize(9.5);
    doc.text(topLabel, xMm, yMm);
    doc.text(roleTitle, xMm, yMm + 4.5);
    if (withStamp && stampInfo) {
      const fittedStamp =
        stampWidthPx !== stampSizePx
          ? { width: stampWidthMm, height: stampMm }
          : fitContainDimensions(stampInfo.width, stampInfo.height, stampWidthMm, stampMm);
      const stampCenterX = xMm + 4.8 + stampOffsetX * PX_TO_MM;
      const stampCenterY = yMm + 16 + stampOffsetY * PX_TO_MM;
      doc.addImage(
        stampInfo.dataUrl,
        'PNG',
        stampCenterX - fittedStamp.width / 2,
        stampCenterY - fittedStamp.height / 2,
        fittedStamp.width,
        fittedStamp.height
      );
    }
    if (sigInfo) {
      const fittedSig =
        sigWidthPx && sigWidthPx > 0
          ? { width: Number((sigWidthPx * PX_TO_MM).toFixed(2)), height: sigBoxH }
          : fitContainDimensions(sigInfo.width, sigInfo.height, sigMaxW, sigBoxH);
      doc.addImage(
        sigInfo.dataUrl,
        'PNG',
        xMm + sigOffsetX * PX_TO_MM,
        yMm + 15 - fittedSig.height / 2 + sigOffsetY * PX_TO_MM,
        fittedSig.width,
        fittedSig.height
      );
    }
    doc.setFont(pdfFont, 'bold');
    doc.text(personName, xMm, yMm + 25.5);
    const nameW = doc.getTextWidth(personName);
    doc.setLineWidth(0.25);
    doc.line(xMm, yMm + 26.2, xMm + nameW, yMm + 26.2);
    doc.setFont(pdfFont, 'normal');
    doc.text(`NIP. ${personNip || '-'}`, xMm, yMm + 30);
  };

  const stampOnKepsek = sigPos.showStamp;
  const stampOnGuru = false;

  const usableWidth = pageWidth - marginX * 2;
  let kepsekX = marginX + 6;
  let kepsekY = cursorY;
  let guruX = pageWidth - marginX - 65;
  let guruY = cursorY;

  const maxSigX = pageWidth - marginX - 40;
  if (sigPos.preset === 'kanan-kiri') {
    guruX = marginX + 6;
    kepsekX = pageWidth - marginX - 65;
  } else if (sigPos.preset === 'kiri') {
    kepsekX = marginX + 6;
    guruX = marginX + 6;
    guruY = cursorY + 35;
  } else if (sigPos.preset === 'tengah') {
    kepsekX = pageWidth / 2 - 58;
    guruX = pageWidth / 2 + 12;
  } else if (sigPos.preset === 'kanan') {
    kepsekX = pageWidth - marginX - 65;
    guruX = pageWidth - marginX - 65;
    guruY = cursorY + 35;
  } else if (sigPos.preset === 'bebas') {
    kepsekX = Math.min(maxSigX, marginX + (usableWidth * sigPos.principalX) / 100);
    kepsekY = cursorY + sigPos.principalY * PX_TO_MM;
    guruX = Math.min(maxSigX, marginX + (usableWidth * sigPos.teacherX) / 100);
    guruY = cursorY + sigPos.teacherY * PX_TO_MM;
  }

  drawPdfSigBlock(
    kepsekX,
    kepsekY,
    'Mengetahui,',
    settings.principalTitle,
    settings.principalName,
    settings.principalNip,
    kepsekSigInfo,
    stampOnKepsek,
    kepsekSigSizePx,
    kepsekSigWidthPx,
    kepsekSigOffsetX,
    kepsekSigOffsetY
  );
  drawPdfSigBlock(
    guruX,
    guruY,
    `${settings.signatureLocation}, ${formatLongDateId(getTodayISO())}`,
    signer.roleLabel,
    signer.name,
    signer.nip,
    guruSigInfo,
    stampOnGuru,
    guruSigSizePx,
    guruSigWidthPx,
    guruSigOffsetX,
    guruSigOffsetY
  );

  const totalPdfPages = doc.getNumberOfPages();
  if (totalPdfPages > 1) {
    for (let p = 1; p <= totalPdfPages; p++) {
      doc.setPage(p);
      doc.setFont(pdfFont, 'italic');
      doc.setFontSize(7.5);
      doc.setTextColor(71, 85, 105);
      if (p > 1) {
        doc.text(
          `LANJUTAN — ${upperTitle} (Hal. ${p} dari ${totalPdfPages})`,
          marginX,
          9
        );
      }
      if (p < totalPdfPages) {
        doc.text(
          `Catatan: Data laporan masih menyambung ke halaman berikutnya (Hal. ${p} dari ${totalPdfPages})`,
          pageWidth - marginX,
          pageHeight - 6,
          { align: 'right' }
        );
      }
      doc.setTextColor(0, 0, 0);
    }
  }

  doc.save(filename.endsWith('.pdf') ? filename : `${filename}.pdf`);
}

export async function exportPreviewDomToWordDoc(options: {
  previewElement: HTMLElement;
  title: string;
  filename: string;
  orientation: PaperOrientation;
  paperSize?: PaperSizeId;
  cssPageSize: string;
  fontFamily: PrintFontFamily;
}) {
  const clone = options.previewElement.cloneNode(true) as HTMLElement;

  // Remove interactive UI hints & preview-only elements before exporting
  clone.querySelectorAll('[data-export-ignore="true"], [data-word-remove="true"]').forEach((el) => el.remove());

  // Reveal Word-only layout helpers
  clone.querySelectorAll('[data-word-only="true"]').forEach((el) => {
    const htmlEl = el as HTMLElement;
    htmlEl.style.display = htmlEl.getAttribute('data-word-display') || 'block';
  });

  // Rasterize inline SVG ornaments marked with data-svg-to-png="true" into crisp PNG <img>s for Word
  const svgOrnaments = Array.from(clone.querySelectorAll('svg[data-svg-to-png="true"]')) as SVGSVGElement[];
  await Promise.all(
    svgOrnaments.map(async (svg) => {
      try {
        const w = Number(svg.getAttribute('data-png-width') || svg.getAttribute('width') || '180');
        const h = Number(svg.getAttribute('data-png-height') || svg.getAttribute('height') || '140');
        const clonedSvg = svg.cloneNode(true) as SVGSVGElement;
        clonedSvg.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
        clonedSvg.setAttribute('width', String(w));
        clonedSvg.setAttribute('height', String(h));
        const svgString = new XMLSerializer().serializeToString(clonedSvg);
        const blob = new Blob([svgString], { type: 'image/svg+xml;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const pngDataUrl = await new Promise<string | null>((resolve) => {
          const img = new Image();
          img.onload = () => {
            const canvas = document.createElement('canvas');
            const scale = 2;
            canvas.width = w * scale;
            canvas.height = h * scale;
            const ctx = canvas.getContext('2d');
            if (!ctx) {
              resolve(null);
              return;
            }
            ctx.scale(scale, scale);
            ctx.drawImage(img, 0, 0, w, h);
            resolve(canvas.toDataURL('image/png'));
          };
          img.onerror = () => resolve(null);
          img.src = url;
        });
        URL.revokeObjectURL(url);
        if (pngDataUrl) {
          const imgEl = document.createElement('img');
          imgEl.setAttribute('src', pngDataUrl);
          imgEl.setAttribute('width', String(w));
          imgEl.setAttribute('height', String(h));
          imgEl.style.width = `${w}px`;
          imgEl.style.height = `${h}px`;
          imgEl.style.display = 'block';
          svg.replaceWith(imgEl);
        }
      } catch {
        // Ignore non-critical ornament conversion failure
      }
    })
  );

  // Ensure every Kop Surat double border & spacing render identically in MS Word
  clone.querySelectorAll('[data-kop-wrapper="true"]').forEach((el) => {
    const kopWrapper = el as HTMLElement;
    kopWrapper.style.borderBottom = '4px double #000000';
    kopWrapper.style.setProperty('mso-border-bottom-alt', 'thick-thin-medium-gap windowtext 3pt');
    kopWrapper.style.paddingBottom = '10px';
    kopWrapper.style.marginBottom = '16px';
  });

  // Composite Stamp + Signature overlays into single crisp PNGs so MS Word matches Preview 1:1
  const sigMediaBoxes = Array.from(clone.querySelectorAll('[data-sig-media="true"]')) as HTMLElement[];
  await Promise.all(
    sigMediaBoxes.map(async (box) => {
      const stampSrc = box.getAttribute('data-stamp-src') || '';
      const sigSrc = box.getAttribute('data-sig-src') || '';
      if (!stampSrc && !sigSrc) {
        box.innerHTML = '&nbsp;';
        return;
      }
      const alignCenter = box.getAttribute('data-align-center') === 'true';
      const stampLeftPx = Number(box.getAttribute('data-stamp-left') || '0');
      const stampTopPx = Number(box.getAttribute('data-stamp-top') || '0');
      const stampSizePx = Number(box.getAttribute('data-stamp-size') || '70');
      const stampWidthAttr = Number(box.getAttribute('data-stamp-width') || '0');
      const sigLeftPx = Number(box.getAttribute('data-sig-left') || '0');
      const sigTopPx = Number(box.getAttribute('data-sig-top') || '0');
      const sigHeightPx = Number(box.getAttribute('data-sig-height') || '60');
      const sigMaxWidthPx = Number(box.getAttribute('data-sig-max-width') || String(Math.round(sigHeightPx * 2.85)));
      const sigWidthAttr = Number(box.getAttribute('data-sig-width') || '0');
      const boxWidthAttr = Number(box.getAttribute('data-sig-box-width') || '220');

      const comp = await compositeSignatureMediaToPng({
        stampSrc: stampSrc || null,
        stampLeftPx,
        stampTopPx,
        stampSizePx,
        stampWidthPx: stampWidthAttr > 0 ? stampWidthAttr : undefined,
        sigSrc: sigSrc || null,
        sigLeftPx,
        sigTopPx,
        sigHeightPx,
        sigMaxWidthPx,
        sigWidthPx: sigWidthAttr > 0 ? sigWidthAttr : undefined,
        alignCenter,
        boxWidthPx: boxWidthAttr > 0 ? boxWidthAttr : 220,
        boxHeightPx: 72,
      });

      if (comp) {
        box.style.height = 'auto';
        box.style.display = 'block';
        box.style.position = 'static';
        box.innerHTML = `<img src="${comp.dataUrl}" width="${comp.width}" height="${comp.height}" style="width:${comp.width}px; height:${comp.height}px; display:block;${alignCenter ? ' margin:0 auto;' : ''}" />`;
      }
    })
  );

  // Convert all free-positioned signature canvases into MS Word-compatible percentage tables
  clone.querySelectorAll('[data-sig-canvas="true"]').forEach((el) => {
    const sigCanvas = el as HTMLElement;
    const blocks = Array.from(sigCanvas.querySelectorAll('[data-sig-block]')) as HTMLElement[];
    const parsedBlocks = blocks.map((b) => {
      const leftStr = b.style.left || '0%';
      const topStr = b.style.top || '0px';
      const xPct = parseFloat(leftStr) || 0;
      const yPx = parseFloat(topStr) || 0;
      const inner = b.firstElementChild ? b.innerHTML : '';
      return { xPct, yPx, html: inner };
    });
    const wrapper = document.createElement('div');
    wrapper.innerHTML = buildWordFreeSigTableHtml(parsedBlocks);
    sigCanvas.replaceWith(wrapper);
  });

  // Convert chart grid into an MS Word-compatible table layout
  const chartGrids = Array.from(clone.querySelectorAll('[data-chart-grid="true"]')) as HTMLElement[];
  chartGrids.forEach((grid) => {
    const cols = Number(grid.getAttribute('data-chart-cols') || '2');
    const cards = Array.from(grid.querySelectorAll('[data-chart-card="true"]')) as HTMLElement[];
    if (cards.length === 0) return;
    const rowsHtml: string[] = [];
    for (let i = 0; i < cards.length; i += cols) {
      const cells: string[] = [];
      for (let c = 0; c < cols; c++) {
        const card = cards[i + c];
        const widthPct = Math.floor(100 / cols);
        if (card) {
          cells.push(
            `<td style="width:${widthPct}%; vertical-align:top; border:1px solid #000000; padding:8px; background:#ffffff;">${card.innerHTML}</td>`
          );
        } else {
          cells.push(`<td style="width:${widthPct}%; border:none; padding:8px;"></td>`);
        }
      }
      rowsHtml.push(`<tr>${cells.join('')}</tr>`);
    }
    const wrapper = document.createElement('div');
    wrapper.innerHTML = `<table data-layout-table="true" style="width:100%; border-collapse:separate; border-spacing:8px;">${rowsHtml.join('')}</table>`;
    grid.replaceWith(wrapper);
  });

  // Convert all remaining images (Kop logos, charts) to PNG with explicit width/height HTML attributes for Word
  const imgs = Array.from(clone.querySelectorAll('img'));
  await Promise.all(
    imgs.map(async (img) => {
      if (img.hasAttribute('width') && img.hasAttribute('height') && (img.getAttribute('src') || '').startsWith('data:image/png')) {
        return;
      }
      const src = img.getAttribute('src') || '';
      if (!src) return;
      const info = await imageUrlToPngWithMeta(src);
      if (!info) return;
      img.setAttribute('src', info.dataUrl);

      const boxW = parseFloat(img.style.width || '') || 0;
      const boxH = parseFloat(img.style.height || '') || 0;
      if (boxW > 0 && boxH > 0) {
        const fitted = fitContainDimensions(info.width, info.height, boxW, boxH);
        const w = Math.round(fitted.width);
        const h = Math.round(fitted.height);
        img.setAttribute('width', String(w));
        img.setAttribute('height', String(h));
        img.style.width = `${w}px`;
        img.style.height = `${h}px`;
      } else {
        // Chart or full-width image inside Word cell
        const parentSheet = img.closest('[data-report-sheet="true"]') as HTMLElement | null;
        const sheetOrientAttr = parentSheet?.getAttribute('data-orientation');
        const imgOrient: PaperOrientation =
          sheetOrientAttr === 'portrait' || sheetOrientAttr === 'landscape'
            ? sheetOrientAttr
            : options.orientation;
        const paperCfg = options.paperSize ? PAPER_SIZE_CONFIG[options.paperSize] : PAPER_SIZE_CONFIG.A4;
        const usableMm = (imgOrient === 'landscape' ? paperCfg.heightMm : paperCfg.widthMm) - 24;
        const usablePx = Math.round(usableMm * 3.7795);
        const isInChartCard = Boolean(img.closest('[data-chart-card="true"], td'));
        const targetW = isInChartCard
          ? Math.round((usablePx - 44) / (options.paperSize === 'A5' && imgOrient === 'portrait' ? 1 : 2))
          : Math.min(info.width, usablePx);
        const fitted = fitContainDimensions(info.width, info.height, targetW, targetW * 2);
        const w = Math.round(fitted.width);
        const h = Math.round(fitted.height);
        img.setAttribute('width', String(w));
        img.setAttribute('height', String(h));
        img.style.width = `${w}px`;
        img.style.height = `${h}px`;
      }
    })
  );

  // Strip card frame styles on outer container and each report sheet
  const sheetEls = Array.from(clone.querySelectorAll('[data-report-sheet="true"]')) as HTMLElement[];
  sheetEls.forEach((sheetEl) => {
    sheetEl.style.border = 'none';
    sheetEl.style.boxShadow = 'none';
    sheetEl.style.padding = '0';
    sheetEl.style.margin = '0';
    sheetEl.style.width = '100%';
    sheetEl.style.maxWidth = 'none';
    sheetEl.style.minWidth = '0';
  });

  const getSheetOrient = (sheetEl: HTMLElement): PaperOrientation => {
    const attr = sheetEl.getAttribute('data-orientation');
    return attr === 'portrait' || attr === 'landscape' ? attr : options.orientation;
  };
  const uniqueOrients = new Set(sheetEls.map(getSheetOrient));
  const hasMixedOrientations = uniqueOrients.size > 1;

  let bodyInnerHtml = '';
  let sectionCss = '';

  if (hasMixedOrientations && sheetEls.length > 0) {
    // Group contiguous sheets of the same orientation into separate Word sections
    const groups: { orientation: PaperOrientation; sheets: HTMLElement[] }[] = [];
    sheetEls.forEach((sheetEl) => {
      const orient = getSheetOrient(sheetEl);
      const last = groups[groups.length - 1];
      if (last && last.orientation === orient) {
        last.sheets.push(sheetEl);
      } else {
        groups.push({ orientation: orient, sheets: [sheetEl] });
      }
    });

    const sectionRules: string[] = [];
    const groupHtmls: string[] = [];

    groups.forEach((grp, gIdx) => {
      const secName = `WordSection${gIdx + 1}`;
      const secSize = options.paperSize
        ? getWordPageSizeCss(options.paperSize, grp.orientation, options.cssPageSize)
        : `${options.cssPageSize} ${grp.orientation}`;
      sectionRules.push(
        `@page ${secName} { size: ${secSize}; mso-page-orientation: ${grp.orientation}; margin: 12mm; }`,
        `div.${secName} { page: ${secName}; }`
      );
      const sheetsHtml = grp.sheets
        .map((s, sIdx) => {
          const br =
            sIdx > 0
              ? '<br clear="all" style="page-break-before:always; break-before:page;" />'
              : '';
          return `${br}${s.outerHTML}`;
        })
        .join('');
      groupHtmls.push(`<div class="${secName}">${sheetsHtml}</div>`);
    });

    sectionCss = sectionRules.join('\n  ');
    bodyInnerHtml = groupHtmls.join('\n');
  } else {
    const singleOrient: PaperOrientation =
      sheetEls.length > 0 ? getSheetOrient(sheetEls[0]) : options.orientation;
    clone.querySelectorAll('[data-page-break="true"]').forEach((el) => {
      const br = document.createElement('br');
      br.setAttribute('clear', 'all');
      br.style.setProperty('page-break-before', 'always');
      br.style.setProperty('break-before', 'page');
      el.parentNode?.insertBefore(br, el);
    });

    clone.style.border = 'none';
    clone.style.boxShadow = 'none';
    clone.style.padding = '0';
    clone.style.margin = '0';
    clone.style.width = '100%';
    clone.style.maxWidth = 'none';
    clone.style.minWidth = '0';

    const wordPageSize = options.paperSize
      ? getWordPageSizeCss(options.paperSize, singleOrient, options.cssPageSize)
      : `${options.cssPageSize} ${singleOrient}`;
    sectionCss = `@page { size: ${wordPageSize}; mso-page-orientation: ${singleOrient}; margin: 12mm; }`;
    bodyInnerHtml = clone.outerHTML;
  }

  const bodyFontCss = getPrintFontCss(options.fontFamily);

  const html = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(options.title)}</title>
<style>
  ${sectionCss}
  body { font-family: ${bodyFontCss}; color: #000000; margin: 0; padding: 0; background: #ffffff; }
  h1, h2, h3, h4, p { margin: 0; padding: 0; }
  h2, h3 { break-after: avoid; page-break-after: avoid; }
  table { border-collapse: collapse; }
  table[data-layout-table="true"] td, table[data-layout-table="true"] th { border: none !important; background: transparent !important; }
  table.report-data-table { width: 100%; border-collapse: collapse; }
  table.report-data-table thead { display: table-header-group; }
  table.report-data-table tr { break-inside: avoid; page-break-inside: avoid; }
  table.report-data-table th, table.report-data-table td { border: 1px solid #000000; padding: 4px 6px; font-size: 8pt; vertical-align: middle; line-height: 1.25; }
  table.report-data-table th { background-color: #f1f5f9; font-weight: bold; }
  [data-sig-zone="true"] { break-inside: avoid; page-break-inside: avoid; break-before: avoid; page-break-before: avoid; }
</style>
</head>
<body>${bodyInnerHtml}</body>
</html>`;

  const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = options.filename.endsWith('.doc')
    ? options.filename
    : `${options.filename}.doc`;
  a.click();
  URL.revokeObjectURL(url);
}
