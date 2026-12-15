import React, { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { RotateCcw } from 'lucide-react';
import { TableLayoutPreference } from '../types';

interface ResizableReportTableProps {
  tableKey: string;
  layout?: TableLayoutPreference;
  defaultFontSizePt: number;
  defaultPadPx?: number;
  onUpdateLayout: (tableKey: string, next: TableLayoutPreference | null) => void;
  children: React.ReactElement<React.TableHTMLAttributes<HTMLTableElement>>;
}

interface OverlayMetrics {
  tableWidthPx: number;
  tableHeightPx: number;
  headerHeightPx: number;
  dividerLefts: number[];
}

type DragState =
  | {
      kind: 'col';
      colIndex: number;
      startX: number;
      initWidths: number[];
      initWidthPct: number;
    }
  | {
      kind: 'width';
      startX: number;
      initWidthPct: number;
      containerWidth: number;
    }
  | {
      kind: 'padding';
      startY: number;
      initPadPx: number;
    }
  | {
      kind: 'scale';
      startX: number;
      startY: number;
      initFontPt: number;
      initPadPx: number;
    };

export const ResizableReportTable: React.FC<ResizableReportTableProps> = ({
  tableKey,
  layout,
  defaultFontSizePt,
  defaultPadPx = 4,
  onUpdateLayout,
  children,
}) => {
  const wrapRef = useRef<HTMLDivElement>(null);
  const [draftLayout, setDraftLayout] = useState<TableLayoutPreference | null>(null);
  const draftRef = useRef<TableLayoutPreference | null>(null);
  const dragRef = useRef<DragState | null>(null);
  const [activeKind, setActiveKind] = useState<DragState['kind'] | null>(null);
  const [activeColIdx, setActiveColIdx] = useState<number | null>(null);
  const [resetEpoch, setResetEpoch] = useState(0);
  const [metrics, setMetrics] = useState<OverlayMetrics>({
    tableWidthPx: 0,
    tableHeightPx: 0,
    headerHeightPx: 26,
    dividerLefts: [],
  });

  const effectiveLayout = draftLayout ?? layout;
  const widthPct = Math.max(50, Math.min(100, effectiveLayout?.widthPct ?? 100));
  const fontSizePt = Math.max(
    5.5,
    Math.min(12, effectiveLayout?.fontSizePt ?? defaultFontSizePt)
  );
  const cellPaddingPx = Math.max(
    1.5,
    Math.min(12, effectiveLayout?.cellPaddingPx ?? defaultPadPx)
  );
  const isCustomized = Boolean(
    layout &&
      (layout.widthPct !== undefined ||
        layout.fontSizePt !== undefined ||
        layout.cellPaddingPx !== undefined ||
        (layout.colWidthsPx && layout.colWidthsPx.length > 0))
  );

  const wasCustomizedRef = useRef(false);
  const hasEffectiveCustom = Boolean(
    effectiveLayout &&
      (effectiveLayout.widthPct !== undefined ||
        effectiveLayout.fontSizePt !== undefined ||
        effectiveLayout.cellPaddingPx !== undefined ||
        (effectiveLayout.colWidthsPx && effectiveLayout.colWidthsPx.length > 0))
  );

  // Sync inline styles onto rendered table/cells & measure column borders
  useLayoutEffect(() => {
    if (wasCustomizedRef.current && !hasEffectiveCustom) {
      wasCustomizedRef.current = false;
      setResetEpoch((n) => n + 1);
      return;
    }
    wasCustomizedRef.current = hasEffectiveCustom;

    const wrap = wrapRef.current;
    if (!wrap) return;
    const tableEl = wrap.querySelector('table.report-data-table') as HTMLTableElement | null;
    if (!tableEl) return;

    const containerW = Math.max(wrap.clientWidth, 1);

    if (effectiveLayout?.widthPct !== undefined && effectiveLayout.widthPct < 100) {
      tableEl.style.width = `${widthPct}%`;
      tableEl.setAttribute('data-custom-width-pct', String(widthPct));
    } else {
      tableEl.style.width = '100%';
      tableEl.removeAttribute('data-custom-width-pct');
    }

    if (effectiveLayout?.fontSizePt !== undefined) {
      tableEl.style.fontSize = `${fontSizePt}pt`;
    }

    if (effectiveLayout?.cellPaddingPx !== undefined) {
      const horizPad = Math.max(2, Math.round(cellPaddingPx * 1.25));
      tableEl.querySelectorAll('th, td').forEach((cell) => {
        const el = cell as HTMLElement;
        el.style.paddingTop = `${cellPaddingPx}px`;
        el.style.paddingBottom = `${cellPaddingPx}px`;
        el.style.paddingLeft = `${horizPad}px`;
        el.style.paddingRight = `${horizPad}px`;
      });
    }

    const ths = Array.from(
      tableEl.querySelectorAll('thead tr:first-child th')
    ) as HTMLElement[];

    const customCols = effectiveLayout?.colWidthsPx;
    if (customCols && customCols.length === ths.length && ths.length > 0) {
      const targetTableW = (containerW * widthPct) / 100;
      const sumCols = customCols.reduce((acc, w) => acc + Math.max(18, w), 0);
      const scale = sumCols > 0 ? targetTableW / sumCols : 1;
      tableEl.style.tableLayout = 'fixed';
      ths.forEach((th, idx) => {
        const w = Math.max(18, Math.round(customCols[idx] * scale * 10) / 10);
        th.style.width = `${w}px`;
        th.style.minWidth = `${w}px`;
        th.style.maxWidth = `${w}px`;
      });
      tableEl.querySelectorAll('th, td').forEach((cell) => {
        const el = cell as HTMLElement;
        el.style.whiteSpace = 'normal';
        el.style.wordBreak = 'normal';
        el.style.overflowWrap = 'break-word';
      });
    }

    const tblRect = tableEl.getBoundingClientRect();
    const theadEl = tableEl.querySelector('thead') as HTMLElement | null;
    const theadRect = theadEl?.getBoundingClientRect();
    const dividerLefts = ths.map((th) => {
      const r = th.getBoundingClientRect();
      return Math.round(r.right - tblRect.left);
    });

    setMetrics({
      tableWidthPx: Math.round(tblRect.width),
      tableHeightPx: Math.round(tblRect.height),
      headerHeightPx: Math.max(22, Math.round(theadRect?.height || 26)),
      dividerLefts,
    });
  }, [effectiveLayout, hasEffectiveCustom, widthPct, fontSizePt, cellPaddingPx, children, resetEpoch]);

  useEffect(() => {
    const handlePointerMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag) return;
      const base = draftRef.current ?? layout ?? {};

      if (drag.kind === 'col') {
        const dx = e.clientX - drag.startX;
        const cols = [...drag.initWidths];
        const i = drag.colIndex;
        if (i < cols.length - 1) {
          const minCol = 22;
          const pairSum = cols[i] + cols[i + 1];
          const maxFirst = Math.max(minCol, pairSum - minCol);
          const nextFirst = Math.max(minCol, Math.min(maxFirst, Math.round(cols[i] + dx)));
          const nextSecond = pairSum - nextFirst;
          cols[i] = nextFirst;
          cols[i + 1] = nextSecond;
          const next: TableLayoutPreference = { ...base, colWidthsPx: cols };
          draftRef.current = next;
          setDraftLayout(next);
        } else {
          // Last column right edge adjusts overall table width % smoothly
          const totalInit = Math.max(120, cols.reduce((a, b) => a + b, 0));
          const containerW = Math.max(
            120,
            Math.round((totalInit * 100) / Math.max(50, drag.initWidthPct))
          );
          const nextWidthPx = Math.max(
            containerW * 0.5,
            Math.min(containerW, totalInit + dx)
          );
          const nextPct = Math.max(50, Math.min(100, Math.round((nextWidthPx / containerW) * 100)));
          const next: TableLayoutPreference = { ...base, widthPct: nextPct };
          draftRef.current = next;
          setDraftLayout(next);
        }
      } else if (drag.kind === 'width') {
        const dx = e.clientX - drag.startX;
        const initPx = (drag.containerWidth * drag.initWidthPct) / 100;
        const nextPx = Math.max(
          drag.containerWidth * 0.5,
          Math.min(drag.containerWidth, initPx + dx)
        );
        const nextPct = Math.max(
          50,
          Math.min(100, Math.round((nextPx / drag.containerWidth) * 100))
        );
        const next: TableLayoutPreference = { ...base, widthPct: nextPct };
        draftRef.current = next;
        setDraftLayout(next);
      } else if (drag.kind === 'padding') {
        const dy = e.clientY - drag.startY;
        const nextPad = Math.max(
          1.5,
          Math.min(12, Math.round((drag.initPadPx + dy / 10) * 10) / 10)
        );
        const next: TableLayoutPreference = { ...base, cellPaddingPx: nextPad };
        draftRef.current = next;
        setDraftLayout(next);
      } else if (drag.kind === 'scale') {
        const dx = e.clientX - drag.startX;
        const dy = e.clientY - drag.startY;
        const delta = (dx + dy) / 2;
        const nextFont = Math.max(
          5.5,
          Math.min(11.5, Math.round((drag.initFontPt + delta / 35) * 10) / 10)
        );
        const nextPad = Math.max(
          1.5,
          Math.min(10, Math.round((drag.initPadPx + delta / 45) * 10) / 10)
        );
        const next: TableLayoutPreference = {
          ...base,
          fontSizePt: nextFont,
          cellPaddingPx: nextPad,
        };
        draftRef.current = next;
        setDraftLayout(next);
      }
    };

    const handlePointerUp = () => {
      if (!dragRef.current) return;
      const committed = draftRef.current;
      dragRef.current = null;
      draftRef.current = null;
      setActiveKind(null);
      setActiveColIdx(null);
      setDraftLayout(null);
      if (committed) {
        onUpdateLayout(tableKey, committed);
      }
    };

    window.addEventListener('pointermove', handlePointerMove);
    window.addEventListener('pointerup', handlePointerUp);
    window.addEventListener('pointercancel', handlePointerUp);
    return () => {
      window.removeEventListener('pointermove', handlePointerMove);
      window.removeEventListener('pointerup', handlePointerUp);
      window.removeEventListener('pointercancel', handlePointerUp);
    };
  }, [layout, onUpdateLayout, tableKey]);

  const startColDrag = (colIndex: number, e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    const tableEl = wrapRef.current?.querySelector('table.report-data-table') as
      | HTMLTableElement
      | null;
    if (!tableEl) return;
    const ths = Array.from(
      tableEl.querySelectorAll('thead tr:first-child th')
    ) as HTMLElement[];
    if (ths.length === 0) return;
    const initWidths = ths.map((th) => Math.max(22, Math.round(th.getBoundingClientRect().width)));
    dragRef.current = {
      kind: 'col',
      colIndex,
      startX: e.clientX,
      initWidths,
      initWidthPct: widthPct,
    };
    draftRef.current = layout ?? null;
    setActiveKind('col');
    setActiveColIdx(colIndex);
  };

  const startWidthDrag = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    const containerWidth = Math.max(wrapRef.current?.clientWidth || 700, 120);
    dragRef.current = {
      kind: 'width',
      startX: e.clientX,
      initWidthPct: widthPct,
      containerWidth,
    };
    draftRef.current = layout ?? null;
    setActiveKind('width');
  };

  const startPaddingDrag = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    dragRef.current = {
      kind: 'padding',
      startY: e.clientY,
      initPadPx: cellPaddingPx,
    };
    draftRef.current = layout ?? null;
    setActiveKind('padding');
  };

  const startScaleDrag = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    dragRef.current = {
      kind: 'scale',
      startX: e.clientX,
      startY: e.clientY,
      initFontPt: fontSizePt,
      initPadPx: cellPaddingPx,
    };
    draftRef.current = layout ?? null;
    setActiveKind('scale');
  };

  const handleReset = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDraftLayout(null);
    draftRef.current = null;
    onUpdateLayout(tableKey, null);
    setResetEpoch((n) => n + 1);
  };

  return (
    <div ref={wrapRef} className="relative group/tbl" style={{ width: '100%' }}>
      {/* Floating compact status & reset bar (preview-only, stripped on print/Word) */}
      <div
        data-export-ignore="true"
        className={`no-print absolute -top-6 right-0 z-20 inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[10px] font-sans font-semibold shadow-xs transition-opacity select-none ${
          activeKind
            ? 'opacity-100 bg-indigo-600 text-white border-indigo-700'
            : isCustomized
            ? 'opacity-85 group-hover/tbl:opacity-100 bg-indigo-50 text-indigo-800 border-indigo-200'
            : 'opacity-0 group-hover/tbl:opacity-100 bg-slate-800/90 text-white border-slate-700'
        }`}
      >
        <span className="tabular-nums whitespace-nowrap">
          Lebar {widthPct}% · {fontSizePt}pt · Spasi {cellPaddingPx}px
        </span>
        {isCustomized && (
          <button
            type="button"
            onClick={handleReset}
            className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-white text-indigo-700 hover:bg-indigo-100 border border-indigo-200 transition-colors cursor-pointer"
            title="Kembalikan ukuran & lebar kolom tabel ke bawaan"
          >
            <RotateCcw className="w-2.5 h-2.5" />
            <span>Reset</span>
          </button>
        )}
      </div>

      {/* Rendered Data Table */}
      <React.Fragment key={resetEpoch}>{children}</React.Fragment>

      {/* Interactive Column & Table Edge Resize Overlays (stripped on print/Word) */}
      {metrics.tableWidthPx > 0 && (
        <div
          data-export-ignore="true"
          className="no-print pointer-events-none absolute top-0 left-0 z-20"
          style={{
            width: `${metrics.tableWidthPx}px`,
            height: `${metrics.tableHeightPx}px`,
          }}
        >
          {/* Per-column header divider drag handles */}
          {metrics.dividerLefts.map((leftPx, idx) => {
            const isActiveCol = activeKind === 'col' && activeColIdx === idx;
            return (
              <div
                key={`col-hdl-${idx}`}
                onPointerDown={(e) => startColDrag(idx, e)}
                title={
                  idx < metrics.dividerLefts.length - 1
                    ? 'Tarik kiri/kanan untuk atur lebar kolom'
                    : 'Tarik kiri/kanan untuk atur lebar tabel'
                }
                style={{
                  left: `${leftPx - 4}px`,
                  height: isActiveCol
                    ? `${metrics.tableHeightPx}px`
                    : `${metrics.headerHeightPx}px`,
                  touchAction: 'none',
                }}
                className="pointer-events-auto absolute top-0 w-2 cursor-col-resize group/colhdl flex justify-center"
              >
                <span
                  className={`block h-full transition-all ${
                    isActiveCol
                      ? 'w-0.5 bg-indigo-600'
                      : 'w-0.5 bg-transparent group-hover/colhdl:bg-indigo-500 group-hover/tbl:bg-indigo-400/40'
                  }`}
                />
              </div>
            );
          })}

          {/* Right edge drag handle (Table Width %) */}
          <div
            onPointerDown={startWidthDrag}
            title="Tarik tepi kanan tabel untuk mengatur lebar keseluruhan tabel (50%–100%)"
            style={{ touchAction: 'none' }}
            className="pointer-events-auto absolute top-0 -right-1.5 w-3 h-full cursor-ew-resize group/whdl flex items-center justify-center"
          >
            <span
              className={`block w-1 h-8 rounded-full transition-opacity ${
                activeKind === 'width'
                  ? 'opacity-100 bg-indigo-600'
                  : 'opacity-0 group-hover/tbl:opacity-80 group-hover/whdl:opacity-100 bg-indigo-500'
              }`}
            />
          </div>

          {/* Bottom edge drag handle (Vertical Density / Cell Padding) */}
          <div
            onPointerDown={startPaddingDrag}
            title="Tarik tepi bawah tabel untuk mengatur tinggi baris / kerapatan tabel"
            style={{ touchAction: 'none' }}
            className="pointer-events-auto absolute -bottom-1.5 left-0 w-full h-3 cursor-ns-resize group/phdl flex items-center justify-center"
          >
            <span
              className={`block h-1 w-10 rounded-full transition-opacity ${
                activeKind === 'padding'
                  ? 'opacity-100 bg-indigo-600'
                  : 'opacity-0 group-hover/tbl:opacity-80 group-hover/phdl:opacity-100 bg-indigo-500'
              }`}
            />
          </div>

          {/* Bottom-right corner drag handle (Free Font + Padding Scale) */}
          <div
            onPointerDown={startScaleDrag}
            title="Tarik sudut kanan bawah untuk memperbesar / memperkecil ukuran teks & kepadatan tabel secara bebas"
            style={{ touchAction: 'none' }}
            className={`pointer-events-auto absolute -right-2 -bottom-2 w-4 h-4 cursor-nwse-resize flex items-center justify-center transition-opacity ${
              activeKind === 'scale'
                ? 'opacity-100'
                : 'opacity-0 group-hover/tbl:opacity-100'
            }`}
          >
            <span className="w-2.5 h-2.5 rounded-[2px] bg-white border-2 border-indigo-600 shadow-xs block" />
          </div>
        </div>
      )}
    </div>
  );
};
