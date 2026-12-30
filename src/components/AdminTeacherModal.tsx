import { useEffect, useState, type FormEvent } from 'react';
import { createPortal } from 'react-dom';
import { AlertCircle, Eye, EyeOff, Loader2, X } from 'lucide-react';
import type { NipType, TeacherAccount, TeacherAccountPayload } from '../types';
import { SMP_SUBJECT_OPTIONS } from '../utils/helpers';

interface AdminTeacherModalProps {
  initialTeacher: TeacherAccount | null;
  onClose: () => void;
  onSave: (payload: TeacherAccountPayload) => Promise<void>;
}

const OTHER_SUBJECT_VALUE = '__OTHER__';

export function AdminTeacherModal({
  initialTeacher,
  onClose,
  onSave,
}: AdminTeacherModalProps) {
  const isEditing = Boolean(initialTeacher);

  const initialSubjectInList =
    !initialTeacher?.subject_area ||
    SMP_SUBJECT_OPTIONS.includes(initialTeacher.subject_area);

  const [username, setUsername] = useState(initialTeacher?.username ?? '');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [fullName, setFullName] = useState(initialTeacher?.full_name ?? '');
  const [nipType, setNipType] = useState<NipType>(initialTeacher?.nip_type ?? 'NIP');
  const [nip, setNip] = useState(initialTeacher?.nip ?? '');
  const [subjectChoice, setSubjectChoice] = useState<string>(
    initialTeacher
      ? initialSubjectInList
        ? initialTeacher.subject_area || SMP_SUBJECT_OPTIONS[0]
        : OTHER_SUBJECT_VALUE
      : SMP_SUBJECT_OPTIONS[0],
  );
  const [customSubject, setCustomSubject] = useState(
    initialTeacher && !initialSubjectInList ? initialTeacher.subject_area : '',
  );
  const [schoolName, setSchoolName] = useState(initialTeacher?.school_name ?? '');
  const [principalName, setPrincipalName] = useState(
    initialTeacher?.principal_name ?? '',
  );
  const [principalNipType, setPrincipalNipType] = useState<NipType>(
    initialTeacher?.principal_nip_type ?? 'NIP',
  );
  const [principalNip, setPrincipalNip] = useState(
    initialTeacher?.principal_nip ?? '',
  );
  const [quotaLimit, setQuotaLimit] = useState<number>(
    initialTeacher?.quota_limit ?? 20,
  );
  const [expiredAt, setExpiredAt] = useState<string>(
    initialTeacher?.expired_at ? initialTeacher.expired_at.slice(0, 10) : '',
  );
  const [isActive, setIsActive] = useState<boolean>(
    initialTeacher ? initialTeacher.is_active : true,
  );
  const [isSaving, setIsSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape' && !isSaving) onClose();
    }
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isSaving, onClose]);

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setErrorMsg(null);

    const resolvedSubject =
      subjectChoice === OTHER_SUBJECT_VALUE
        ? customSubject.trim()
        : subjectChoice.trim();

    if (!username.trim()) {
      setErrorMsg('Username wajib diisi.');
      return;
    }
    if (!isEditing && password.length < 4) {
      setErrorMsg('Password wajib diisi minimal 4 karakter untuk akun guru baru.');
      return;
    }
    if (!fullName.trim()) {
      setErrorMsg('Nama Lengkap Guru & Gelar wajib diisi.');
      return;
    }
    if (!resolvedSubject) {
      setErrorMsg('Mata Pelajaran wajib dipilih atau diisi.');
      return;
    }
    if (!schoolName.trim()) {
      setErrorMsg('Nama Sekolah wajib diisi.');
      return;
    }
    if (!principalName.trim()) {
      setErrorMsg('Nama Kepala Sekolah & Gelar wajib diisi.');
      return;
    }

    const payload: TeacherAccountPayload = {
      ...(initialTeacher?.id ? { id: initialTeacher.id } : {}),
      username: username.trim(),
      ...(password.trim() ? { password: password.trim() } : {}),
      full_name: fullName.trim(),
      nip_type: nipType,
      nip: nip.trim(),
      subject_area: resolvedSubject,
      school_name: schoolName.trim(),
      principal_name: principalName.trim(),
      principal_nip_type: principalNipType,
      principal_nip: principalNip.trim(),
      quota_limit: Math.max(0, Math.round(Number(quotaLimit) || 0)),
      expired_at: expiredAt.trim() ? expiredAt.trim() : null,
      is_active: isActive,
    };

    setIsSaving(true);
    try {
      await onSave(payload);
      onClose();
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal menyimpan akun guru.',
      );
    } finally {
      setIsSaving(false);
    }
  }

  return createPortal(
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/55 p-4 backdrop-blur-[1px]"
      onClick={(e) => {
        if (e.target === e.currentTarget && !isSaving) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="teacher-modal-title"
        className="animate-fade-in flex max-h-[92vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl"
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <p className="text-xs font-semibold text-emerald-700">
              Identitas Guru & Sekolah Melekat
            </p>
            <h2
              id="teacher-modal-title"
              className="text-lg font-bold text-slate-900"
            >
              {isEditing ? `Edit Akun Guru (${initialTeacher?.username})` : 'Tambah Akun Guru Baru'}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={isSaving}
            aria-label="Tutup formulir guru"
            className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        {/* Form Body */}
        <form onSubmit={handleSubmit} className="flex flex-1 flex-col overflow-hidden" noValidate>
          <div className="flex-1 space-y-5 overflow-y-auto px-6 py-5">
            {errorMsg && (
              <div
                role="alert"
                className="flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
              >
                <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" aria-hidden="true" />
                <span>{errorMsg}</span>
              </div>
            )}

            {/* 1. Akun Login */}
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label
                  htmlFor="teacher-username"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Username <span className="text-red-600">*</span>
                </label>
                <input
                  id="teacher-username"
                  type="text"
                  required
                  value={username}
                  onChange={(e) => setUsername(e.target.value)}
                  placeholder="Contoh: guru_budi"
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor="teacher-password"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Password{' '}
                  {isEditing ? (
                    <span className="font-normal text-slate-400">(Kosongkan jika tetap)</span>
                  ) : (
                    <span className="text-red-600">*</span>
                  )}
                </label>
                <div className="relative">
                  <input
                    id="teacher-password"
                    type={showPassword ? 'text' : 'password'}
                    required={!isEditing}
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder={isEditing ? 'Isi hanya jika ingin mengubah' : 'Buat password akun'}
                    className="block w-full rounded-xl border border-slate-300 bg-white py-2.5 pl-3.5 pr-10 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={showPassword ? 'Sembunyikan password guru' : 'Tampilkan password guru'}
                    className="absolute inset-y-0 right-0 flex items-center px-3 text-slate-400 hover:text-indigo-800"
                  >
                    {showPassword ? (
                      <EyeOff className="h-4 w-4" aria-hidden="true" />
                    ) : (
                      <Eye className="h-4 w-4" aria-hidden="true" />
                    )}
                  </button>
                </div>
              </div>
            </div>

            {/* 2 & 3. Identitas Guru */}
            <div className="space-y-4 border-t border-slate-100 pt-4">
              <div>
                <label
                  htmlFor="teacher-fullname"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Nama Lengkap Guru & Gelar <span className="text-red-600">*</span>
                </label>
                <input
                  id="teacher-fullname"
                  type="text"
                  required
                  value={fullName}
                  onChange={(e) => setFullName(e.target.value)}
                  placeholder="Contoh: Budi Santoso, S.Pd."
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <span className="mb-1.5 block text-sm font-medium text-slate-800">
                  Identitas Kepegawaian Guru
                </span>
                <div className="flex flex-col gap-2.5 sm:flex-row sm:items-center">
                  <div
                    role="radiogroup"
                    aria-label="Jenis nomor kepegawaian guru"
                    className="inline-flex shrink-0 rounded-xl bg-slate-100 p-1"
                  >
                    {(['NIP', 'NIPPPK'] as const).map((type) => (
                      <button
                        key={type}
                        type="button"
                        role="radio"
                        aria-checked={nipType === type}
                        onClick={() => setNipType(type)}
                        className={`rounded-lg px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                          nipType === type
                            ? 'bg-white text-indigo-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {type}
                      </button>
                    ))}
                  </div>
                  <input
                    id="teacher-nip"
                    aria-label="Nomor NIP atau NIPPPK guru"
                    type="text"
                    value={nip}
                    onChange={(e) => setNip(e.target.value)}
                    placeholder={`Masukkan nomor ${nipType} guru (opsional)`}
                    className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                </div>
              </div>

              {/* 4. Mata Pelajaran */}
              <div>
                <label
                  htmlFor="teacher-subject"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Mata Pelajaran <span className="text-red-600">*</span>
                </label>
                <select
                  id="teacher-subject"
                  value={subjectChoice}
                  onChange={(e) => setSubjectChoice(e.target.value)}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                >
                  {SMP_SUBJECT_OPTIONS.map((subj) => (
                    <option key={subj} value={subj}>
                      {subj}
                    </option>
                  ))}
                  <option value={OTHER_SUBJECT_VALUE}>
                    Mata Pelajaran Lainnya (ketik sendiri)...
                  </option>
                </select>
                {subjectChoice === OTHER_SUBJECT_VALUE && (
                  <input
                    id="teacher-custom-subject"
                    aria-label="Ketik nama mata pelajaran lainnya"
                    type="text"
                    required
                    value={customSubject}
                    onChange={(e) => setCustomSubject(e.target.value)}
                    placeholder="Ketik nama mata pelajaran, misal: Bahasa Sunda"
                    className="mt-2 block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                )}
              </div>
            </div>

            {/* 5, 6, 7. Identitas Sekolah & Kepala Sekolah (Melekat pada guru) */}
            <div className="space-y-4 border-t border-slate-100 pt-4">
              <div>
                <label
                  htmlFor="teacher-school"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Nama Sekolah <span className="text-red-600">*</span>
                </label>
                <input
                  id="teacher-school"
                  type="text"
                  required
                  value={schoolName}
                  onChange={(e) => setSchoolName(e.target.value)}
                  placeholder="Contoh: SMP Negeri 1 Nusantara"
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor="teacher-principal"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Nama Kepala Sekolah & Gelar <span className="text-red-600">*</span>
                </label>
                <input
                  id="teacher-principal"
                  type="text"
                  required
                  value={principalName}
                  onChange={(e) => setPrincipalName(e.target.value)}
                  placeholder="Contoh: Dra. Siti Aminah, M.Pd."
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <span className="mb-1.5 block text-sm font-medium text-slate-800">
                  Identitas Kepegawaian Kepala Sekolah
                </span>
                <div className="flex flex-col gap-2.5 sm:flex-row sm:items-center">
                  <div
                    role="radiogroup"
                    aria-label="Jenis nomor kepegawaian kepala sekolah"
                    className="inline-flex shrink-0 rounded-xl bg-slate-100 p-1"
                  >
                    {(['NIP', 'NIPPPK'] as const).map((type) => (
                      <button
                        key={type}
                        type="button"
                        role="radio"
                        aria-checked={principalNipType === type}
                        onClick={() => setPrincipalNipType(type)}
                        className={`rounded-lg px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                          principalNipType === type
                            ? 'bg-white text-indigo-900 shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {type}
                      </button>
                    ))}
                  </div>
                  <input
                    id="teacher-principal-nip"
                    aria-label="Nomor NIP atau NIPPPK kepala sekolah"
                    type="text"
                    value={principalNip}
                    onChange={(e) => setPrincipalNip(e.target.value)}
                    placeholder={`Masukkan nomor ${principalNipType} kepala sekolah (opsional)`}
                    className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                </div>
              </div>
            </div>

            {/* 8. Kuota, Masa Berlaku & Status Aktif */}
            <div className="grid grid-cols-1 gap-4 border-t border-slate-100 pt-4 sm:grid-cols-3">
              <div>
                <label
                  htmlFor="teacher-quota"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Batas Kuota Generate
                </label>
                <input
                  id="teacher-quota"
                  type="number"
                  min={0}
                  max={1000}
                  value={quotaLimit}
                  onChange={(e) => setQuotaLimit(Number(e.target.value))}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor="teacher-expired"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Tanggal Kedaluwarsa <span className="font-normal text-slate-400">(Opsional)</span>
                </label>
                <input
                  id="teacher-expired"
                  type="date"
                  value={expiredAt}
                  onChange={(e) => setExpiredAt(e.target.value)}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div className="flex flex-col justify-end">
                <label className="flex cursor-pointer items-center justify-between rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-2.5">
                  <span className="text-sm font-medium text-slate-800">
                    Status Aktif
                  </span>
                  <input
                    id="teacher-active"
                    type="checkbox"
                    checked={isActive}
                    onChange={(e) => setIsActive(e.target.checked)}
                    className="h-4 w-4 rounded border-slate-300 text-emerald-600 focus:ring-emerald-600"
                  />
                </label>
              </div>
            </div>
          </div>

          {/* Footer */}
          <div className="flex items-center justify-end gap-3 border-t border-slate-200 bg-slate-50 px-6 py-4">
            <button
              type="button"
              onClick={onClose}
              disabled={isSaving}
              className="rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-100 whitespace-nowrap"
            >
              Batal
            </button>
            <button
              type="submit"
              disabled={isSaving}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap"
            >
              {isSaving ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>Menyimpan...</span>
                </>
              ) : (
                <span>{isEditing ? 'Simpan Perubahan' : 'Simpan Akun Guru'}</span>
              )}
            </button>
          </div>
        </form>
      </div>
    </div>,
    document.body,
  );
}
