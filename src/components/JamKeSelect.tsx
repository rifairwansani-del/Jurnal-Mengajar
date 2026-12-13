import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Check, ChevronDown, RotateCcw } from 'lucide-react';

interface JamKeSelectProps {
  id: string;
  value: string;
  onChange: (value: string) => void;
  extraOptions?: string[];
  periodTimeLabels?: Record<number, string>;
  className?: string;
}

const PERIOD_NUMBERS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];

function parseJamKeToNumbers(raw: string): { numbers: Set<number>; hasNonNumeric: boolean } {
  const cleaned = (raw || '').trim();
  const numbers = new Set<number>();
  if (!cleaned || cleaned === '-') {
    return { numbers, hasNonNumeric: false };
  }

  let hasNonNumeric = false;
  const tokens = cleaned
    .split(/[,;&]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  for (const token of tokens) {
    const rangeMatch = token.match(/^(\d+)\s*[-–—]\s*(\d+)$/);
    if (rangeMatch) {
      const start = parseInt(rangeMatch[1], 10);
      const end = parseInt(rangeMatch[2], 10);
      if (start >= 1 && end >= start && end - start <= 20) {
        for (let n = start; n <= end; n++) {
          numbers.add(n);
        }
        continue;
      }
    }
    if (/^\d+$/.test(token)) {
      const num = parseInt(token, 10);
      if (num >= 1 && num <= 20) {
        numbers.add(num);
        continue;
      }
    }
    hasNonNumeric = true;
  }

  return { numbers, hasNonNumeric };
}

function formatNumbersToJamKe(numbers: Set<number>): string {
  const sorted = Array.from(numbers).sort((a, b) => a - b);
  if (sorted.length === 0) return '';

  const parts: string[] = [];
  let rangeStart = sorted[0];
  let rangeEnd = sorted[0];

  for (let i = 1; i < sorted.length; i++) {
    const current = sorted[i];
    if (current === rangeEnd + 1) {
      rangeEnd = current;
    } else {
      parts.push(rangeStart === rangeEnd ? `${rangeStart}` : `${rangeStart}-${rangeEnd}`);
      rangeStart = current;
      rangeEnd = current;
    }
  }
  parts.push(rangeStart === rangeEnd ? `${rangeStart}` : `${rangeStart}-${rangeEnd}`);

  return parts.join(', ');
}

export function JamKeSelect({
  id,
  value,
  onChange,
  extraOptions = [],
  periodTimeLabels,
  className = '',
}: JamKeSelectProps) {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement | null>(null);

  const parsed = useMemo(() => parseJamKeToNumbers(value), [value]);

  const maxPeriodInOptions = useMemo(() => {
    let max = 12;
    extraOptions.forEach((opt) => {
      const { numbers } = parseJamKeToNumbers(opt);
      numbers.forEach((n) => {
        if (n > max && n <= 16) max = n;
      });
    });
    if (periodTimeLabels) {
      Object.keys(periodTimeLabels).forEach((k) => {
        const num = Number(k);
        if (Number.isInteger(num) && num > max && num <= 16) max = num;
      });
    }
    parsed.numbers.forEach((n) => {
      if (n > max && n <= 16) max = n;
    });
    return max;
  }, [extraOptions, periodTimeLabels, parsed.numbers]);

  const gridPeriods = useMemo(() => {
    if (maxPeriodInOptions <= 12) return PERIOD_NUMBERS;
    return Array.from({ length: maxPeriodInOptions }, (_, idx) => idx + 1);
  }, [maxPeriodInOptions]);

  useEffect(() => {
    if (!open) return;
    const handlePointerDown = (e: MouseEvent | TouchEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('touchstart', handlePointerDown, { passive: true });
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('touchstart', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [open]);

  const togglePeriod = (period: number) => {
    const next = new Set(parsed.numbers);
    if (next.has(period)) {
      next.delete(period);
    } else {
      next.add(period);
    }
    onChange(formatNumbersToJamKe(next));
  };

  const displayLabel = value.trim();

  return (
    <div ref={containerRef} className="relative">
      <button
        id={id}
        type="button"
        onClick={() => setOpen((prev) => !prev)}
        aria-expanded={open}
        aria-haspopup="listbox"
        className={`w-full px-3 py-2 min-h-[44px] sm:min-h-[38px] text-sm border rounded-lg bg-white flex items-center justify-between gap-2 text-left transition-colors app-pressable ${
          open
            ? 'border-indigo-600 ring-2 ring-indigo-600/20'
            : 'border-slate-200 hover:border-slate-300'
        } ${className}`}
      >
        <span className={`truncate ${displayLabel ? 'text-slate-900 font-medium' : 'text-slate-400'}`}>
          {displayLabel || '--Pilih Jam Ke--'}
        </span>
        <ChevronDown
          className={`w-4 h-4 text-slate-400 shrink-0 transition-transform duration-150 ${
            open ? 'rotate-180 text-indigo-600' : ''
          }`}
        />
      </button>

      {open && (
        <div
          role="listbox"
          aria-multiselectable="true"
          className="mt-1.5 sm:mt-1.5 sm:absolute sm:left-0 sm:top-full sm:w-80 sm:z-50 w-full max-w-full bg-white border border-slate-200 rounded-xl shadow-lg p-3 space-y-3"
        >
          <div className="flex items-center justify-between gap-2">
            <div>
              <p className="text-xs font-bold text-slate-800">Pilih Jam Ke-</p>
              <p className="text-[11px] text-slate-500">Bisa pilih lebih dari 1 (mis. 1, 2 atau 3, 7)</p>
            </div>
            {displayLabel && (
              <button
                type="button"
                onClick={() => onChange('')}
                className="inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-semibold text-slate-600 hover:text-rose-600 hover:bg-rose-50 transition-colors"
              >
                <RotateCcw className="w-3 h-3" />
                Reset
              </button>
            )}
          </div>

          <div className="grid grid-cols-4 gap-1.5">
            {gridPeriods.map((num) => {
              const selected = parsed.numbers.has(num);
              const timeLabel = periodTimeLabels?.[num] || '';
              return (
                <button
                  key={num}
                  type="button"
                  role="option"
                  aria-selected={selected}
                  title={timeLabel ? `Jam ke-${num} (${timeLabel})` : `Jam ke-${num}`}
                  onClick={() => togglePeriod(num)}
                  className={`min-h-[44px] py-1 px-1 rounded-lg border text-xs font-semibold flex flex-col items-center justify-center leading-tight transition-all app-pressable ${
                    selected
                      ? 'bg-indigo-600 border-indigo-600 text-white shadow-sm'
                      : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-indigo-50 hover:border-indigo-300'
                  }`}
                >
                  <span className="inline-flex items-center gap-0.5">
                    <span>{num}</span>
                    {selected && <Check className="w-3 h-3" />}
                  </span>
                  {timeLabel && (
                    <span
                      className={`text-[9px] font-mono-tabular font-normal mt-0.5 truncate max-w-full ${
                        selected ? 'text-indigo-100' : 'text-slate-400'
                      }`}
                    >
                      {timeLabel.split(/\s*-\s*/)[0]}
                    </span>
                  )}
                </button>
              );
            })}
          </div>

          <div className="pt-2 border-t border-slate-100 space-y-2">
            <div className="flex items-center gap-1.5">
              <input
                type="text"
                value={value}
                onChange={(e) => onChange(e.target.value)}
                placeholder="Atau ketik manual (mis. 1-2, 7)"
                className="flex-1 min-w-0 px-2.5 py-1.5 text-xs border border-slate-200 rounded-lg bg-slate-50 focus:bg-white focus:outline-none focus:border-indigo-600"
              />
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="px-3 py-1.5 min-h-[34px] rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold shrink-0 app-pressable"
              >
                Selesai
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
