import React, { useEffect, useState } from 'react';
import { Eye, EyeOff, KeyRound, PenLine, Stamp, Trash2, Upload, UserCog } from 'lucide-react';
import { SessionState, UserAccount } from '../types';
import { compressImageFileToDataUrl } from '../utils/portalHelpers';
import { FormModal } from './FormModal';
import { SignaturePadModal } from './SignaturePadModal';

interface SelfProfileModalProps {
  open: boolean;
  account: UserAccount | null;
  session: SessionState;
  onClose: () => void;
  onSaveAccount: (
    account: UserAccount,
    previousId?: string,
    credentials?: { username?: string; password?: string }
  ) => Promise<{ ok: boolean; error?: string }>;
  onToast: (type: 'success' | 'error' | 'info', message: string) => void;
}

export function SelfProfileModal({
  open,
  account,
  session,
  onClose,
  onSaveAccount,
  onToast,
}: SelfProfileModalProps) {
  const [name, setName] = useState('');
  const [nip, setNip] = useState('');
  const [signatureImage, setSignatureImage] = useState('');
  const [schoolStampImage, setSchoolStampImage] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [sigModalOpen, setSigModalOpen] = useState(false);
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (!open) return;
    setName(account?.name || session.userName || '');
    setNip(account?.nip || '');
    setSignatureImage(account?.signatureImage || '');
    setSchoolStampImage(account?.schoolStampImage || '');
    setNewPassword('');
    setShowPassword(false);
  }, [open, account, session.userName]);

  if (!open || !account) return null;

  const isPrincipal = account.role === 'Kepala Sekolah' || session.userRole === 'Kepala Sekolah';

  const handleUploadStamp = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const compressed = await compressImageFileToDataUrl(file, 360, 0.88);
      setSchoolStampImage(compressed);
      onToast('success', 'Gambar stempel berhasil dimuat.');
    } catch {
      onToast('error', 'Gagal memproses file gambar stempel.');
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim()) {
      onToast('error', 'Nama lengkap tidak boleh kosong.');
      return;
    }
    setSaving(true);
    try {
      const updated: UserAccount = {
        ...account,
        name: name.trim(),
        nip: nip.trim(),
        signatureImage,
        schoolStampImage: isPrincipal ? schoolStampImage : '',
      };
      const credPayload = newPassword.trim()
        ? { username: account.username || session.username || '', password: newPassword.trim() }
        : undefined;
      const res = await onSaveAccount(updated, undefined, credPayload);
      if (res.ok) {
        onToast('success', 'Profil & tanda tangan Anda berhasil diperbarui.');
        onClose();
      } else {
        onToast('error', res.error || 'Gagal menyimpan profil.');
      }
    } finally {
      setSaving(false);
    }
  };

  return (
    <>
      <FormModal
        open={open}
        title="Profil & Tanda Tangan Saya"
        subtitle={`Peran: ${account.role} · ${account.email}`}
        maxWidthClass="max-w-lg"
        onClose={onClose}
      >
        <form onSubmit={(e) => void handleSubmit(e)} className="p-5 space-y-4">
          <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 flex items-center gap-3">
            <div className="w-9 h-9 rounded-lg bg-indigo-100 text-indigo-700 flex items-center justify-center shrink-0">
              <UserCog className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <p className="text-xs font-semibold text-slate-900 truncate">{account.email}</p>
              <p className="text-[11px] text-slate-500">
                Peran sistem: <strong className="text-slate-700">{account.role}</strong> (diatur oleh Admin)
              </p>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label htmlFor="self-prof-name" className="block text-xs font-semibold text-slate-700 mb-1">
                Nama Lengkap &amp; Gelar
              </label>
              <input
                id="self-prof-name"
                type="text"
                value={name}
                onChange={(e) => setName(e.target.value)}
                required
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>
            <div>
              <label htmlFor="self-prof-nip" className="block text-xs font-semibold text-slate-700 mb-1">
                NIP
              </label>
              <input
                id="self-prof-nip"
                type="text"
                value={nip}
                onChange={(e) => setNip(e.target.value)}
                placeholder="Opsional"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
              />
            </div>
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1.5">
              Tanda Tangan Digital (TTD)
            </label>
            <div className="flex flex-col sm:flex-row sm:items-center gap-3 p-3 border border-slate-200 rounded-lg bg-slate-50">
              {signatureImage ? (
                <img
                  src={signatureImage}
                  alt="Preview TTD"
                  className="h-14 max-w-[160px] object-contain bg-white border border-slate-200 rounded p-1"
                />
              ) : (
                <div className="h-14 w-32 flex items-center justify-center border border-dashed border-slate-300 rounded bg-white text-[11px] text-slate-400">
                  Belum ada TTD
                </div>
              )}
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => setSigModalOpen(true)}
                  className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5"
                >
                  <PenLine className="w-3.5 h-3.5" />
                  {signatureImage ? 'Ubah TTD' : 'Buat / Unggah TTD'}
                </button>
                {signatureImage && (
                  <button
                    type="button"
                    onClick={() => setSignatureImage('')}
                    className="app-pressable min-h-[44px] sm:min-h-0 px-3 sm:px-2.5 py-2 sm:py-1.5 rounded-lg border border-rose-200 text-rose-600 hover:bg-rose-50 text-xs font-semibold inline-flex items-center gap-1"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    Hapus
                  </button>
                )}
              </div>
            </div>
          </div>

          {isPrincipal && (
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                Stempel Sekolah (Khusus Kepala Sekolah)
              </label>
              <div className="flex flex-col sm:flex-row sm:items-center gap-3 p-3 border border-slate-200 rounded-lg bg-slate-50">
                {schoolStampImage ? (
                  <img
                    src={schoolStampImage}
                    alt="Preview Stempel"
                    className="h-14 w-14 object-contain bg-white border border-slate-200 rounded p-1"
                  />
                ) : (
                  <div className="h-14 w-14 flex items-center justify-center border border-dashed border-slate-300 rounded bg-white text-slate-400">
                    <Stamp className="w-5 h-5" />
                  </div>
                )}
                <div className="flex flex-wrap gap-2">
                  <label className="app-pressable min-h-[44px] sm:min-h-0 px-3 py-2 sm:py-1.5 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5 cursor-pointer">
                    <Upload className="w-3.5 h-3.5" />
                    Unggah PNG Stempel
                    <input type="file" accept="image/*" className="hidden" onChange={handleUploadStamp} />
                  </label>
                  {schoolStampImage && (
                    <button
                      type="button"
                      onClick={() => setSchoolStampImage('')}
                      className="app-pressable min-h-[44px] sm:min-h-0 px-3 sm:px-2.5 py-2 sm:py-1.5 rounded-lg border border-rose-200 text-rose-600 hover:bg-rose-50 text-xs font-semibold inline-flex items-center gap-1"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      Hapus
                    </button>
                  )}
                </div>
              </div>
            </div>
          )}

          {account.username && (
            <div>
              <label htmlFor="self-prof-pass" className="block text-xs font-semibold text-slate-700 mb-1">
                Ubah Password Login Manual (Opsional · Username: <span className="font-mono">{account.username}</span>)
              </label>
              <div className="relative">
                <KeyRound className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  id="self-prof-pass"
                  type={showPassword ? 'text' : 'password'}
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  placeholder="Kosongkan jika tidak ingin mengganti password"
                  className="w-full pl-9 pr-11 py-2 text-sm border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-600"
                />
                <button
                  type="button"
                  onClick={() => setShowPassword((v) => !v)}
                  className="absolute right-1 top-1/2 -translate-y-1/2 w-10 h-10 flex items-center justify-center text-slate-400 hover:text-slate-600"
                  aria-label="Lihat password"
                >
                  {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                </button>
              </div>
            </div>
          )}

          <div className="flex flex-col-reverse sm:flex-row justify-end gap-2 pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={onClose}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              Tutup
            </button>
            <button
              type="submit"
              disabled={saving}
              className="app-pressable min-h-[44px] sm:min-h-0 px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white text-xs font-semibold"
            >
              {saving ? 'Menyimpan...' : 'Simpan Profil'}
            </button>
          </div>
        </form>
      </FormModal>

      <SignaturePadModal
        open={sigModalOpen}
        title="Tanda Tangan Digital Saya"
        initialImage={signatureImage}
        onClose={() => setSigModalOpen(false)}
        onSave={(dataUrl) => {
          setSignatureImage(dataUrl);
          setSigModalOpen(false);
        }}
      />
    </>
  );
}
