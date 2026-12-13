import React, { useEffect, useRef, useState } from 'react';
import { X } from 'lucide-react';

interface FormModalProps {
  open: boolean;
  title: string;
  subtitle?: string;
  maxWidthClass?: string;
  closeOnBackdrop?: boolean;
  closeOnEscape?: boolean;
  onClose: () => void;
  children: React.ReactNode;
}

export function FormModal({
  open,
  title,
  subtitle,
  maxWidthClass = 'max-w-4xl',
  closeOnBackdrop = false,
  closeOnEscape = false,
  onClose,
  children,
}: FormModalProps) {
  const [dismissHintVisible, setDismissHintVisible] = useState(false);
  const [nudgeActive, setNudgeActive] = useState(false);
  const hintTimerRef = useRef<number | null>(null);
  const nudgeTimerRef = useRef<number | null>(null);

  useEffect(() => {
    if (!open) {
      setDismissHintVisible(false);
      setNudgeActive(false);
      return;
    }
    if (!closeOnEscape) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [open, closeOnEscape, onClose]);

  useEffect(() => {
    return () => {
      if (hintTimerRef.current !== null) window.clearTimeout(hintTimerRef.current);
      if (nudgeTimerRef.current !== null) window.clearTimeout(nudgeTimerRef.current);
    };
  }, []);

  if (!open) return null;

  const handleBackdropClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.target !== e.currentTarget) return;
    if (closeOnBackdrop) {
      onClose();
      return;
    }
    setNudgeActive(true);
    setDismissHintVisible(true);
    if (nudgeTimerRef.current !== null) window.clearTimeout(nudgeTimerRef.current);
    if (hintTimerRef.current !== null) window.clearTimeout(hintTimerRef.current);
    nudgeTimerRef.current = window.setTimeout(() => setNudgeActive(false), 200);
    hintTimerRef.current = window.setTimeout(() => setDismissHintVisible(false), 2600);
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1.5px] flex items-end sm:items-center justify-center p-0 sm:p-5"
      onClick={handleBackdropClick}
      role="dialog"
      aria-modal="true"
    >
      <div
        className={`bg-white border border-slate-200 rounded-t-3xl sm:rounded-2xl ${maxWidthClass} w-full shadow-2xl overflow-hidden flex flex-col max-h-[92dvh] sm:max-h-[90vh] pb-safe sm:pb-0 transition-transform duration-150 ${
          nudgeActive ? 'scale-[1.008] ring-2 ring-indigo-500/50' : ''
        }`}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="sm:hidden flex justify-center pt-2.5 pb-1 bg-slate-50/70 shrink-0">
          <span className="w-10 h-1 rounded-full bg-slate-300" />
        </div>
        <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200 bg-slate-50/70 flex items-start justify-between gap-3 shrink-0">
          <div className="min-w-0">
            <h2 className="text-base font-bold text-slate-900 leading-snug">{title}</h2>
            {subtitle && (
              <p className="text-xs text-slate-500 mt-0.5 leading-snug">{subtitle}</p>
            )}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {dismissHintVisible && (
              <span
                role="status"
                aria-live="polite"
                className="hidden sm:inline-block text-[11px] font-medium text-indigo-700 whitespace-nowrap"
              >
                Klik Simpan atau Tutup (X)
              </span>
            )}
            <button
              type="button"
              onClick={onClose}
              title="Tutup (X)"
              className="app-pressable min-w-[44px] min-h-[44px] sm:min-w-0 sm:min-h-0 -mr-2 -my-1.5 sm:m-0 sm:p-1.5 flex items-center justify-center rounded-xl sm:rounded-lg text-slate-500 hover:text-slate-800 hover:bg-slate-200/70 transition-colors shrink-0"
              aria-label="Tutup pop-up"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="overflow-y-auto table-scroll flex-1">{children}</div>
      </div>
    </div>
  );
}
