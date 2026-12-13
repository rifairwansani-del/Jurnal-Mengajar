import React, { useState } from 'react';
import { BookOpenCheck, Download, Smartphone, WifiOff, X } from 'lucide-react';
import { useOnlineStatus, usePWAInstall } from '../hooks/usePWAInstall';
import { ThemeId } from '../types';
import { PORTAL_THEMES } from '../utils/themeConfig';

interface SplashScreenProps {
  title?: string;
  subtitle?: string;
  logoUrl?: string;
  themeId?: ThemeId;
  statusText?: string;
}

export const SplashScreen: React.FC<SplashScreenProps> = ({
  title = 'Portal E-Guru',
  subtitle = 'Jurnal Mengajar, Presensi & Penilaian',
  logoUrl,
  themeId = 'slate-indigo',
  statusText = 'Menyiapkan ruang kerja...',
}) => {
  const theme = PORTAL_THEMES[themeId] || PORTAL_THEMES['slate-indigo'];
  const isDark = theme.isDark;

  return (
    <div
      className={`fixed inset-0 z-[120] flex flex-col items-center justify-between px-6 py-10 pt-safe pb-safe ${
        isDark
          ? 'bg-slate-950 text-white'
          : 'bg-gradient-to-br from-[#eef2ff] via-[#f6f1fb] to-[#fdf1eb] text-[#1e1b3a]'
      }`}
      role="status"
      aria-live="polite"
    >
      <div />

      <div className="flex flex-col items-center text-center max-w-xs w-full app-view-enter">
        <div
          className="w-24 h-24 rounded-[28px] p-1.5 shadow-2xl flex items-center justify-center mb-5 border border-white/60"
          style={{
            background: isDark
              ? `linear-gradient(135deg, ${theme.swatchPrimary}, #1e293b)`
              : `linear-gradient(135deg, ${theme.swatchPrimary}, #7c3aed)`,
          }}
        >
          {logoUrl ? (
            <img
              src={logoUrl}
              alt={title}
              referrerPolicy="no-referrer"
              className="w-full h-full rounded-[22px] object-contain bg-white p-2"
            />
          ) : (
            <BookOpenCheck className="w-11 h-11 text-white" />
          )}
        </div>

        <h1 className="font-display text-2xl font-extrabold tracking-tight">{title}</h1>
        <p
          className={`mt-1.5 text-xs sm:text-sm leading-relaxed ${
            isDark ? 'text-slate-400' : 'text-slate-600'
          }`}
        >
          {subtitle}
        </p>

        <div className="mt-7 w-48 h-1.5 rounded-full overflow-hidden bg-slate-200/80 dark:bg-slate-800">
          <div
            className="h-full w-1/2 rounded-full splash-progress-bar"
            style={{ backgroundColor: theme.swatchPrimary }}
          />
        </div>
        <p
          className={`mt-3 text-xs font-medium ${
            isDark ? 'text-slate-300' : 'text-slate-500'
          }`}
        >
          {statusText}
        </p>
      </div>

      <p
        className={`text-[11px] font-medium tracking-wide ${
          isDark ? 'text-slate-500' : 'text-slate-400'
        }`}
      >
        Portal Akademik Terpadu
      </p>
    </div>
  );
};

interface PWAInstallButtonProps {
  compact?: boolean;
  className?: string;
}

export const PWAInstallButton: React.FC<PWAInstallButtonProps> = ({
  compact = false,
  className = '',
}) => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={() => {
          void install();
        }}
        title="Pasang Portal E-Guru ke layar utama HP atau desktop (PWA)"
        className={`app-pressable inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 min-h-[44px] sm:min-h-[36px] py-2 sm:py-1.5 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${className}`}
      >
        <Download className="w-4 h-4 sm:w-3.5 sm:h-3.5 shrink-0" />
        <span>{compact ? 'Pasang App' : 'Pasang Aplikasi HP'}</span>
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          title="Panduan pasang aplikasi di iPhone / iPad"
          className={`app-pressable inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 min-h-[44px] sm:min-h-[36px] py-2 sm:py-1.5 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${className}`}
        >
          <Smartphone className="w-4 h-4 sm:w-3.5 sm:h-3.5 shrink-0" />
          <span>{compact ? 'Pasang iOS' : 'Pasang di iPhone/iPad'}</span>
        </button>

        {showIOSGuide && (
          <div
            className="fixed inset-0 z-[95] flex items-end sm:items-center justify-center bg-slate-900/50 backdrop-blur-[1px] sm:p-4"
            onClick={() => setShowIOSGuide(false)}
          >
            <div
              className="w-full sm:max-w-sm rounded-t-3xl sm:rounded-2xl bg-white border border-slate-200 p-5 pb-safe shadow-2xl"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="w-10 h-1 rounded-full bg-slate-200 mx-auto mb-4 sm:hidden" />
              <div className="flex items-start justify-between gap-3">
                <div className="flex items-center gap-2.5">
                  <div className="w-10 h-10 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0">
                    <Smartphone className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">Pasang di iPhone / iPad</h3>
                    <p className="text-xs text-slate-500">Mode aplikasi layar penuh (PWA)</p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => setShowIOSGuide(false)}
                  aria-label="Tutup panduan instalasi"
                  className="min-w-[44px] min-h-[44px] -mr-2 -mt-2 flex items-center justify-center rounded-xl text-slate-400 hover:bg-slate-100 hover:text-slate-600"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <ol className="mt-4 space-y-2.5 text-sm sm:text-xs text-slate-600 leading-relaxed list-decimal pl-5">
                <li>
                  Buka portal ini melalui browser <strong>Safari</strong>, lalu ketuk tombol{' '}
                  <strong>Bagikan (Share)</strong> pada bilah navigasi.
                </li>
                <li>
                  Gulir ke bawah dan pilih <strong>Tambahkan ke Layar Utama (Add to Home Screen)</strong>.
                </li>
                <li>
                  Ketuk <strong>Tambah (Add)</strong> untuk menjalankan Portal E-Guru seperti aplikasi HP.
                </li>
              </ol>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                className="app-pressable mt-5 w-full min-h-[44px] rounded-xl bg-indigo-600 py-2.5 text-sm sm:text-xs font-semibold text-white hover:bg-indigo-700 transition-colors cursor-pointer"
              >
                Mengerti
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};

export const OfflineIndicator: React.FC = () => {
  const isOnline = useOnlineStatus();

  if (isOnline) return null;

  return (
    <div className="no-print fixed bottom-[calc(4.75rem+env(safe-area-inset-bottom))] lg:bottom-4 left-3 right-3 sm:left-4 sm:right-auto z-[75] flex items-center gap-2 rounded-xl bg-amber-600 px-3.5 py-2.5 text-xs font-semibold text-white shadow-lg border border-amber-500">
      <WifiOff className="w-4 h-4 shrink-0" />
      <span>Mode Offline — Menampilkan data cache perangkat.</span>
    </div>
  );
};
