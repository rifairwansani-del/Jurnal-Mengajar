import React, { useEffect, useState } from 'react';
import {
  AlertCircle,
  ArrowRight,
  Calendar,
  Eye,
  EyeOff,
  GraduationCap,
  KeyRound,
  Layers,
  Loader2,
  Lock,
  LogOut,
  ShieldCheck,
  User,
} from 'lucide-react';
import { SemesterType, SystemSettings } from '../types';

interface LoginViewProps {
  settings: SystemSettings;
  authLoading: boolean;
  signingIn: boolean;
  accessDeniedMessage: string | null;
  pendingUserEmail: string | null;
  serverHasCredentials?: boolean;
  onGoogleLogin: (
    academicYear: string,
    semester: SemesterType,
    applyPeriodOverride?: boolean
  ) => Promise<void>;
  onCredentialsLogin: (
    username: string,
    password: string,
    academicYear: string,
    semester: SemesterType,
    applyPeriodOverride?: boolean
  ) => Promise<void>;
  onSwitchAccount: () => Promise<void>;
}

export function LoginView({
  settings,
  authLoading,
  signingIn,
  accessDeniedMessage,
  pendingUserEmail,
  serverHasCredentials = true,
  onGoogleLogin,
  onCredentialsLogin,
  onSwitchAccount,
}: LoginViewProps) {
  const [loginMode, setLoginMode] = useState<'credentials' | 'google'>('credentials');
  const [academicYear, setAcademicYear] = useState(settings.academicYear || '');
  const [semester, setSemester] = useState<SemesterType | ''>(settings.semester || 'Ganjil');
  const [periodChangedByUser, setPeriodChangedByUser] = useState(false);
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');
  const [logoImgFailed, setLogoImgFailed] = useState(false);

  const yearOptions = React.useMemo(() => {
    const set = new Set(settings.masterAcademicYears);
    if (settings.academicYear) set.add(settings.academicYear);
    if (academicYear) set.add(academicYear);
    return Array.from(set).filter(Boolean).sort();
  }, [settings.masterAcademicYears, settings.academicYear, academicYear]);

  useEffect(() => {
    if (periodChangedByUser) return;
    if (settings.academicYear) setAcademicYear(settings.academicYear);
    if (settings.semester) setSemester(settings.semester);
  }, [settings.academicYear, settings.semester, periodChangedByUser]);

  const handleGoogleClick = async () => {
    setErrorMsg('');
    if (!academicYear || !semester) {
      setErrorMsg('Pilih Tahun Ajaran dan Semester terlebih dahulu.');
      return;
    }
    try {
      await onGoogleLogin(academicYear, semester, periodChangedByUser);
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal masuk dengan akun sekolah.'
      );
    }
  };

  const handleCredentialsSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg('');
    if (!academicYear || !semester) {
      setErrorMsg('Pilih Tahun Ajaran dan Semester terlebih dahulu.');
      return;
    }
    const cleanUser = username.trim();
    if (!cleanUser || !password) {
      setErrorMsg('Username dan password wajib diisi.');
      return;
    }
    try {
      await onCredentialsLogin(cleanUser, password, academicYear, semester, periodChangedByUser);
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Username atau password tidak sesuai.'
      );
    }
  };

  return (
    <div className="relative min-h-[100dvh] overflow-x-clip bg-gradient-to-b from-[#cbb7f3] via-[#dbd0f7] to-[#e7defa] flex items-center justify-center px-3 py-5 sm:p-8 pt-safe pb-safe">
      {/* Soft Pastel Lavender Studio Room Atmosphere */}
      <div className="pointer-events-none absolute inset-0 overflow-hidden" aria-hidden="true">
        {/* Ambient Soft Light Washes */}
        <div className="absolute -top-28 left-[10%] w-[420px] h-[420px] rounded-full bg-white/30 blur-3xl" />
        <div className="absolute top-10 right-[8%] w-[380px] h-[380px] rounded-full bg-[#ffe8c8]/30 blur-3xl" />

        {/* Soft Clay Cloud Left */}
        <div className="hidden sm:block absolute top-10 left-[12%] w-32 h-11 rounded-full bg-[#faf7ff]/90 shadow-[0_10px_22px_rgba(128,99,196,0.12),inset_0_-3px_6px_rgba(186,166,232,0.28)]">
          <div className="absolute -top-5 left-5 w-14 h-14 rounded-full bg-[#fcfaff]" />
          <div className="absolute -top-7 left-12 w-16 h-16 rounded-full bg-white" />
        </div>

        {/* Soft Clay Cloud Right */}
        <div className="hidden md:block absolute top-8 right-[24%] w-28 h-10 rounded-full bg-[#faf7ff]/90 shadow-[0_10px_22px_rgba(128,99,196,0.12),inset_0_-3px_6px_rgba(186,166,232,0.28)]">
          <div className="absolute -top-4 left-4 w-12 h-12 rounded-full bg-[#fcfaff]" />
          <div className="absolute -top-6 left-10 w-14 h-14 rounded-full bg-white" />
        </div>

        {/* Hanging Lavender Pendant Lamp (Top Right) */}
        <div className="hidden md:flex flex-col items-center absolute top-0 right-[8%] z-0">
          <div className="w-1 h-16 bg-[#a98fe3]" />
          <div className="w-4 h-3 rounded-t-full bg-[#9b7edc]" />
          <div className="w-20 h-11 rounded-t-[2rem] rounded-b-lg bg-gradient-to-b from-[#b496f2] to-[#9874e3] shadow-[0_12px_24px_rgba(124,87,204,0.22),inset_0_3px_6px_rgba(255,255,255,0.45)]" />
          <div className="w-9 h-3.5 -mt-1 rounded-b-full bg-[#fff3c4] shadow-[0_8px_28px_10px_rgba(255,232,163,0.48)]" />
        </div>

        {/* Wooden Wall Shelf with Pastel Books & Desk Planter (Right) */}
        <div className="hidden xl:block absolute top-[43%] right-[6%]">
          <div className="flex items-end gap-2 px-3">
            <div className="flex items-end gap-1">
              <div className="w-4 h-14 rounded-t-md bg-[#94b8f0] shadow-xs" />
              <div className="w-4 h-12 rounded-t-md bg-[#f5a9bc] shadow-xs" />
              <div className="w-4 h-11 rounded-t-md bg-[#fbe094] shadow-xs" />
            </div>
            <div className="w-11 h-10 rounded-2xl bg-[#f7d8df] shadow-[inset_0_-3px_6px_rgba(219,154,173,0.35)] flex flex-col items-center justify-center relative ml-1">
              <div className="flex justify-between w-8 -mt-4 mb-1">
                <span className="w-2.5 h-2.5 bg-[#f7d8df] rotate-45 rounded-xs" />
                <span className="w-2.5 h-2.5 bg-[#f7d8df] rotate-45 rounded-xs" />
              </div>
              <div className="flex items-center gap-2">
                <span className="w-1.5 h-1.5 rounded-full bg-[#4c3859]" />
                <span className="w-1.5 h-1.5 rounded-full bg-[#4c3859]" />
              </div>
              <span className="w-2 h-1 rounded-full bg-[#e38da2] mt-0.5" />
            </div>
          </div>
          <div className="w-40 h-3 rounded-full bg-gradient-to-b from-[#e4be9c] to-[#c99b76] shadow-[0_8px_16px_rgba(124,87,204,0.18)]" />
        </div>

        {/* Potted Plant on Wooden Stand (Bottom Right) */}
        <div className="hidden lg:flex flex-col items-center absolute bottom-12 right-[10%]">
          <div className="relative w-20 h-16 flex items-end justify-center -mb-2">
            <div className="w-6 h-12 rounded-full bg-gradient-to-t from-[#589c4e] to-[#83c46e] -rotate-25 origin-bottom shadow-xs" />
            <div className="w-7 h-14 rounded-full bg-gradient-to-t from-[#4c8f43] to-[#7ec269] z-10 -mx-1 shadow-xs" />
            <div className="w-6 h-12 rounded-full bg-gradient-to-t from-[#589c4e] to-[#83c46e] rotate-25 origin-bottom shadow-xs" />
          </div>
          <div className="w-16 h-12 rounded-b-2xl rounded-t-md bg-gradient-to-b from-[#b594f0] to-[#9873de] shadow-[0_8px_18px_rgba(110,77,184,0.22),inset_0_2px_4px_rgba(255,255,255,0.4)] z-10" />
          <div className="flex items-start justify-between w-14 -mt-1">
            <div className="w-2 h-7 bg-[#d1a47e] rounded-b-full rotate-12" />
            <div className="w-2 h-7 bg-[#c4946e] rounded-b-full -rotate-12" />
          </div>
        </div>

        {/* Circular Lavender Stage Floor */}
        <div className="absolute -bottom-24 left-1/2 -translate-x-1/2 w-[1120px] max-w-[140vw] h-48 rounded-[100%] bg-gradient-to-b from-[#cbb7f2] via-[#bda3eb] to-[#ab8de0] border-t-2 border-white/45 shadow-[0_-10px_30px_rgba(130,96,204,0.14)]" />
      </div>

      {/* Main Centered Cream-White Claymorphic Card */}
      <div className="relative z-20 w-full max-w-[420px]">
          {/* Pedestal Ground Shadow */}
          <div
            className="mx-auto w-[84%] h-5 bg-[#7a56c7]/25 rounded-full blur-md translate-y-3"
            aria-hidden="true"
          />

          <div className="relative bg-[#fdfbf9] rounded-[2rem] sm:rounded-[2.4rem] px-5 py-6 sm:px-8 sm:py-8 border-[3px] border-white shadow-[0_28px_60px_-14px_rgba(91,59,165,0.28),0_8px_18px_-6px_rgba(91,59,165,0.16),inset_0_-8px_16px_rgba(147,125,204,0.12),inset_0_4px_12px_rgba(255,255,255,1)]">
            {/* Top 3D Squircle Emblem + Heading */}
            <div className="text-center">
              <div className="inline-flex items-center justify-center mb-3.5">
                {settings.identity?.sidebarLogo && !logoImgFailed ? (
                  <span className="w-16 h-16 rounded-[1.35rem] bg-white p-2 border border-[#ede7fa] shadow-[0_12px_24px_-6px_rgba(135,93,232,0.28),inset_0_2px_4px_rgba(255,255,255,0.95)] flex items-center justify-center">
                    <img
                      src={settings.identity.sidebarLogo}
                      alt="Logo Sekolah"
                      referrerPolicy="no-referrer"
                      onError={() => setLogoImgFailed(true)}
                      className="w-full h-full object-contain"
                    />
                  </span>
                ) : (
                  <span className="relative w-16 h-16 rounded-[1.35rem] bg-gradient-to-b from-[#b794f6] to-[#875de8] shadow-[0_14px_26px_-6px_rgba(135,93,232,0.5),inset_0_3px_5px_rgba(255,255,255,0.55)] flex items-center justify-center">
                    <GraduationCap className="w-8 h-8 text-white" strokeWidth={2.2} />
                    <svg
                      viewBox="0 0 24 24"
                      className="w-3.5 h-3.5 text-[#ffe17d] absolute top-2.5 right-2.5 drop-shadow-xs"
                      fill="currentColor"
                      aria-hidden="true"
                    >
                      <path d="M12 2l2.3 5.7L20 10l-5.7 2.3L12 18l-2.3-5.7L4 10l5.7-2.3L12 2z" />
                    </svg>
                  </span>
                )}
              </div>

              <h1 className="font-display text-[1.65rem] sm:text-[1.85rem] font-extrabold tracking-tight text-[#251b47] leading-tight text-balance">
                {settings.identity?.loginTitle || 'Selamat Datang!'}
              </h1>
              <p className="mt-1 text-xs sm:text-sm font-medium text-[#655d82]">
                {settings.identity?.loginSubtitle || 'Silakan login untuk melanjutkan'}
              </p>
            </div>

            <div className="mt-6 space-y-4">
              {/* Compact Tactile Academic Year & Semester Selectors */}
              <div className="grid grid-cols-1 min-[376px]:grid-cols-2 gap-2.5">
                <div className="flex items-center gap-2 bg-[#f6f3fc] rounded-full p-1.5 pr-3 border border-[#ebe4fa] shadow-[inset_0_2px_4px_rgba(109,84,181,0.06)]">
                  <span className="w-8 h-8 rounded-full bg-white text-[#7e58dc] shadow-xs flex items-center justify-center shrink-0">
                    <Calendar className="w-3.5 h-3.5" />
                  </span>
                  <select
                    id="login-year"
                    aria-label="Tahun Ajaran"
                    value={academicYear}
                    onChange={(e) => {
                      setAcademicYear(e.target.value);
                      setPeriodChangedByUser(true);
                    }}
                    className="compact-select w-full min-h-[38px] bg-transparent text-sm sm:text-xs font-semibold text-[#31255a] focus:outline-none cursor-pointer tabular-nums"
                  >
                    <option value="">Tahun Ajaran</option>
                    {yearOptions.map((yr) => (
                      <option key={yr} value={yr}>
                        {yr}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="flex items-center gap-2 bg-[#f6f3fc] rounded-full p-1.5 pr-3 border border-[#ebe4fa] shadow-[inset_0_2px_4px_rgba(109,84,181,0.06)]">
                  <span className="w-8 h-8 rounded-full bg-white text-[#7e58dc] shadow-xs flex items-center justify-center shrink-0">
                    <Layers className="w-3.5 h-3.5" />
                  </span>
                  <select
                    id="login-semester"
                    aria-label="Semester"
                    value={semester}
                    onChange={(e) => {
                      setSemester(e.target.value as SemesterType | '');
                      setPeriodChangedByUser(true);
                    }}
                    className="compact-select w-full min-h-[38px] bg-transparent text-sm sm:text-xs font-semibold text-[#31255a] focus:outline-none cursor-pointer"
                  >
                    <option value="">Semester</option>
                    <option value="Ganjil">Ganjil</option>
                    <option value="Genap">Genap</option>
                  </select>
                </div>
              </div>

              {accessDeniedMessage && (
                <div className="rounded-2xl bg-amber-50 border border-amber-200 p-4 space-y-2.5">
                  <div className="flex items-start gap-2.5">
                    <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                    <div className="text-xs text-amber-900 space-y-1">
                      <p className="font-bold">Akses Belum Diaktifkan</p>
                      {pendingUserEmail && (
                        <p className="font-mono-tabular text-[11px] text-amber-800">
                          Akun: {pendingUserEmail}
                        </p>
                      )}
                      <p className="leading-relaxed">{accessDeniedMessage}</p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={onSwitchAccount}
                    className="w-full py-2 px-3 rounded-full bg-white border border-amber-300 hover:bg-amber-100/60 text-amber-900 text-xs font-semibold inline-flex items-center justify-center gap-1.5 transition-colors whitespace-nowrap shrink-0"
                  >
                    <LogOut className="w-3.5 h-3.5" />
                    <span>Ganti Akun Sekolah</span>
                  </button>
                </div>
              )}

              {errorMsg && (
                <div className="px-4 py-2.5 rounded-2xl bg-rose-50 border border-rose-200 text-xs font-medium text-rose-700 text-center">
                  {errorMsg}
                </div>
              )}

              {loginMode === 'credentials' && !serverHasCredentials && !errorMsg && (
                <div className="px-4 py-3 rounded-2xl bg-amber-50 border border-amber-200 text-[11px] font-medium text-amber-900 text-center leading-relaxed space-y-2">
                  <p>
                    Cache kredensial server baru dimulai ulang. Admin perlu masuk 1x lewat Akun
                    Sekolah untuk menyinkronkan ulang data dari Cloud.
                  </p>
                  <button
                    type="button"
                    onClick={() => {
                      setLoginMode('google');
                      setErrorMsg('');
                    }}
                    className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-full bg-amber-100 hover:bg-amber-200/80 text-amber-950 font-semibold transition-colors whitespace-nowrap shrink-0"
                  >
                    <ShieldCheck className="w-3.5 h-3.5" />
                    <span>Buka Login Akun Sekolah</span>
                  </button>
                </div>
              )}

              {loginMode === 'credentials' ? (
                <form onSubmit={handleCredentialsSubmit} className="space-y-3.5">
                  <div className="relative">
                    <User className="w-4 h-4 text-[#8c7fb0] absolute left-4 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      id="login-username"
                      type="text"
                      autoComplete="username"
                      value={username}
                      onChange={(e) => setUsername(e.target.value)}
                      placeholder="Username"
                      aria-label="Username"
                      className="w-full pl-11 pr-4 py-3 rounded-full bg-[#f6f3fc] border border-[#ebe4fa] text-sm font-medium text-[#2b1f51] placeholder:text-[#8c7fb0] shadow-[inset_0_2px_5px_rgba(109,84,181,0.07)] focus:outline-none focus:bg-white focus:border-[#9d7cf0] focus:ring-2 focus:ring-[#cbb5fa]/50 transition-all"
                    />
                  </div>

                  <div className="relative">
                    <Lock className="w-4 h-4 text-[#8c7fb0] absolute left-4 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      id="login-password"
                      type={showPassword ? 'text' : 'password'}
                      autoComplete="current-password"
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                      placeholder="Password"
                      aria-label="Password"
                      className="w-full pl-11 pr-11 py-3 rounded-full bg-[#f6f3fc] border border-[#ebe4fa] text-sm font-medium text-[#2b1f51] placeholder:text-[#8c7fb0] shadow-[inset_0_2px_5px_rgba(109,84,181,0.07)] focus:outline-none focus:bg-white focus:border-[#9d7cf0] focus:ring-2 focus:ring-[#cbb5fa]/50 transition-all"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPassword((prev) => !prev)}
                      aria-label={showPassword ? 'Sembunyikan password' : 'Tampilkan password'}
                      className="absolute right-1.5 top-1/2 -translate-y-1/2 w-10 h-10 flex items-center justify-center text-[#8c7fb0] hover:text-[#5c4996] rounded-full transition-colors"
                    >
                      {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                    </button>
                  </div>

                  <button
                    type="submit"
                    disabled={authLoading || signingIn}
                    className="app-pressable w-full min-h-[48px] mt-1 py-3.5 px-6 rounded-full bg-gradient-to-b from-[#a782f7] to-[#8457e6] hover:from-[#9d74f5] hover:to-[#794be0] disabled:opacity-60 disabled:cursor-not-allowed text-white text-sm font-bold tracking-wide shadow-[0_12px_24px_-6px_rgba(132,87,230,0.48),inset_0_2px_4px_rgba(255,255,255,0.42)] active:translate-y-0.5 transition-all flex items-center justify-center gap-2 whitespace-nowrap shrink-0"
                  >
                    {authLoading || signingIn ? (
                      <>
                        <Loader2 className="w-4 h-4 animate-spin" />
                        <span>{authLoading ? 'Memeriksa Sesi...' : 'Memverifikasi Akun...'}</span>
                      </>
                    ) : (
                      <>
                        <span>Login</span>
                        <ArrowRight className="w-4 h-4" />
                      </>
                    )}
                  </button>
                </form>
              ) : (
                <div className="space-y-3.5 pt-1">
                  <div className="rounded-2xl bg-[#f6f3fc] border border-[#ebe4fa] px-4 py-3 text-xs text-[#594d7c] leading-relaxed text-center">
                    Gunakan email resmi sekolah yang terdaftar untuk autentikasi Administrator atau
                    Akun Guru terhubung.
                  </div>

                  <button
                    type="button"
                    disabled={authLoading || signingIn}
                    onClick={handleGoogleClick}
                    className="app-pressable w-full min-h-[48px] py-3.5 px-6 rounded-full bg-gradient-to-b from-[#a782f7] to-[#8457e6] hover:from-[#9d74f5] hover:to-[#794be0] disabled:opacity-60 disabled:cursor-not-allowed text-white text-sm font-bold tracking-wide shadow-[0_12px_24px_-6px_rgba(132,87,230,0.48),inset_0_2px_4px_rgba(255,255,255,0.42)] active:translate-y-0.5 transition-all flex items-center justify-center gap-2 whitespace-nowrap shrink-0"
                  >
                    {authLoading || signingIn ? (
                      <>
                        <Loader2 className="w-4 h-4 animate-spin" />
                        <span>{authLoading ? 'Memeriksa Sesi...' : 'Menghubungkan Akun...'}</span>
                      </>
                    ) : (
                      <>
                        <ShieldCheck className="w-4 h-4" />
                        <span>Masuk dengan Akun Sekolah</span>
                        <ArrowRight className="w-4 h-4" />
                      </>
                    )}
                  </button>
                </div>
              )}

              {/* Discreet Auth Mode Switcher (No Social Media Icons) */}
              <div className="pt-1 text-center">
                {loginMode === 'credentials' ? (
                  <button
                    type="button"
                    onClick={() => {
                      setLoginMode('google');
                      setErrorMsg('');
                    }}
                    className="inline-flex items-center justify-center gap-1.5 min-h-[44px] px-3 text-xs font-semibold text-[#6e52c7] hover:text-[#4f34a6] hover:underline underline-offset-4 py-2 transition-colors whitespace-nowrap shrink-0"
                  >
                    <ShieldCheck className="w-3.5 h-3.5" />
                    <span>Masuk menggunakan Akun Sekolah</span>
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => {
                      setLoginMode('credentials');
                      setErrorMsg('');
                    }}
                    className="inline-flex items-center justify-center gap-1.5 min-h-[44px] px-3 text-xs font-semibold text-[#6e52c7] hover:text-[#4f34a6] hover:underline underline-offset-4 py-2 transition-colors whitespace-nowrap shrink-0"
                  >
                    <KeyRound className="w-3.5 h-3.5" />
                    <span>Kembali ke Username &amp; Password</span>
                  </button>
                )}
              </div>
            </div>

            {/* Clean Footer Note */}
            <div className="mt-5 pt-4 border-t border-[#efeaf8] text-center">
              <p className="text-[11px] font-medium text-[#7b7198]">
                {settings.identity?.loginFooterNote || 'Portal E-Guru Cloud'}
              </p>
            </div>
          </div>
        </div>
      </div>
  );
}
