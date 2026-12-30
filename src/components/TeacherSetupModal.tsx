import { useEffect, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  BookMarked,
  CalendarDays,
  CheckCircle2,
  Clock,
  Loader2,
  Lock,
  MapPin,
  Save,
  ShieldCheck,
} from 'lucide-react';
import type { CurriculumEdition, IdentitasTerkunci } from '../types';
import {
  formatSignaturePlaceAndDate,
  getTodayIsoDate,
  normalizeCurriculumEdition,
  normalizeNipType,
  normalizePrintCity,
  normalizePrintDateIso,
} from '../utils/helpers';

export interface TeacherPrintSettingsInput {
  printCity: string;
  printDate: string;
}

interface TeacherSetupModalProps {
  isOpen: boolean;
  isMandatory: boolean;
  identitas: IdentitasTerkunci;
  initialJpPerWeek?: number;
  initialEdition?: CurriculumEdition;
  initialPrintCity?: string;
  initialPrintDate?: string;
  initialFocusSection?: 'jp' | 'print';
  onSave: (
    jpPerWeek: number,
    curriculumEdition: CurriculumEdition,
    printSettings: TeacherPrintSettingsInput,
  ) => Promise<void>;
  onClose?: () => void;
}

const QUICK_JP_OPTIONS: readonly number[] = [2, 3, 4, 5, 6];

export function TeacherSetupModal({
  isOpen,
  isMandatory,
  identitas,
  initialJpPerWeek,
  initialEdition,
  initialPrintCity,
  initialPrintDate,
  initialFocusSection = 'jp',
  onSave,
  onClose,
}: TeacherSetupModalProps) {
  const [jpInput, setJpInput] = useState<string>(() =>
    typeof initialJpPerWeek === 'number' &&
    Number.isFinite(initialJpPerWeek) &&
    initialJpPerWeek >= 1 &&
    initialJpPerWeek <= 12
      ? String(Math.round(initialJpPerWeek))
      : '',
  );
  const [selectedEdition, setSelectedEdition] = useState<CurriculumEdition>(() =>
    normalizeCurriculumEdition(initialEdition),
  );
  const [printCityInput, setPrintCityInput] = useState<string>(() =>
    normalizePrintCity(initialPrintCity),
  );
  const [printDateInput, setPrintDateInput] = useState<string>(() =>
    normalizePrintDateIso(initialPrintDate),
  );
  const [isSaving, setIsSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const printSectionRef = useRef<HTMLDivElement | null>(null);
  const printCityFieldRef = useRef<HTMLInputElement | null>(null);

  // Sync input whenever modal opens with latest stored value
  useEffect(() => {
    if (!isOpen) return;
    setErrorMsg(null);
    setJpInput(
      typeof initialJpPerWeek === 'number' &&
        Number.isFinite(initialJpPerWeek) &&
        initialJpPerWeek >= 1 &&
        initialJpPerWeek <= 12
        ? String(Math.round(initialJpPerWeek))
        : '',
    );
    setSelectedEdition(normalizeCurriculumEdition(initialEdition));
    setPrintCityInput(normalizePrintCity(initialPrintCity));
    setPrintDateInput(normalizePrintDateIso(initialPrintDate));

    if (initialFocusSection === 'print') {
      window.setTimeout(() => {
        printSectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
        printCityFieldRef.current?.focus();
      }, 60);
    }
  }, [
    isOpen,
    initialJpPerWeek,
    initialEdition,
    initialPrintCity,
    initialPrintDate,
    initialFocusSection,
  ]);

  // Lock background scroll & handle Escape (blocked when mandatory)
  useEffect(() => {
    if (!isOpen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        if (isMandatory || isSaving) {
          e.preventDefault();
          e.stopPropagation();
        } else if (onClose) {
          onClose();
        }
      }
    }

    window.addEventListener('keydown', handleKeyDown, true);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKeyDown, true);
    };
  }, [isOpen, isMandatory, isSaving, onClose]);

  if (!isOpen) return null;

  const trimmed = jpInput.trim();
  const parsedJp = trimmed === '' ? Number.NaN : Number(trimmed);
  const isJpValid =
    Number.isFinite(parsedJp) &&
    Number.isInteger(parsedJp) &&
    parsedJp >= 1 &&
    parsedJp <= 12;

  const nipTypeLabel = normalizeNipType(identitas.nip_type);
  const principalNipTypeLabel = normalizeNipType(identitas.principal_nip_type);

  const previewSignatureLine = formatSignaturePlaceAndDate({
    print_city: printCityInput,
    print_date: printDateInput,
  });

  const identityRows = [
    { label: 'Nama Lengkap', value: identitas.full_name || '-' },
    { label: nipTypeLabel, value: identitas.nip || '-', tabular: true },
    { label: 'Mata Pelajaran', value: identitas.subject_area || '-' },
    { label: 'Nama Sekolah', value: identitas.school_name || '-' },
    {
      label: 'Nama Lengkap Kepala Sekolah',
      value: identitas.principal_name || '-',
    },
    {
      label: `${principalNipTypeLabel} Kepala Sekolah`,
      value: identitas.principal_nip || '-',
      tabular: true,
    },
  ];

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!isJpValid || isSaving) return;

    setErrorMsg(null);
    setIsSaving(true);
    try {
      await onSave(parsedJp, selectedEdition, {
        printCity: normalizePrintCity(printCityInput),
        printDate: normalizePrintDateIso(printDateInput),
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Gagal menyimpan pengaturan guru. Silakan coba kembali.',
      );
    } finally {
      setIsSaving(false);
    }
  }

  return (
    <div
      data-testid="teacher-setup-modal-backdrop"
      className="no-print fixed inset-0 z-50 flex items-center justify-center overflow-y-auto bg-slate-950/65 p-4 backdrop-blur-sm sm:p-6"
      onClick={(e) => {
        if (e.target === e.currentTarget && !isMandatory && !isSaving && onClose) {
          onClose();
        }
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="teacher-setup-modal-title"
        data-testid="teacher-setup-modal"
        className="animate-fade-in relative my-auto flex max-h-[92vh] w-full max-w-xl flex-col overflow-hidden rounded-3xl border border-indigo-200/80 bg-white shadow-2xl shadow-slate-950/30"
      >
        {/* Top Accent Header */}
        <div className="shrink-0 border-b border-indigo-100 bg-gradient-to-r from-indigo-950 via-indigo-900 to-slate-900 px-6 py-4 text-white sm:px-7">
          <div className="flex items-start gap-3">
            <div className="mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-2xl border border-white/20 bg-white/12 text-emerald-300">
              <ShieldCheck className="h-5 w-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2
                id="teacher-setup-modal-title"
                className="text-base font-bold tracking-tight text-white sm:text-lg"
              >
                Konfirmasi Identitas, Alokasi JP &amp; Edisi Kurikulum
              </h2>
              <p className="mt-0.5 text-xs leading-relaxed text-indigo-100/90">
                Periksa identitas terkunci Anda, lalu tentukan Alokasi JP per Minggu dan Edisi Kurikulum.
              </p>
            </div>
          </div>
        </div>

        <form onSubmit={handleSubmit} className="flex min-h-0 flex-1 flex-col" noValidate>
          <div className="flex-1 space-y-4 overflow-y-auto px-6 py-4 sm:px-7 sm:py-5">
          {errorMsg && (
            <div
              role="alert"
              data-testid="setup-modal-error"
              className="flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
            >
              <AlertCircle
                className="mt-0.5 h-4 w-4 shrink-0 text-red-600"
                aria-hidden="true"
              />
              <span>{errorMsg}</span>
            </div>
          )}

          {/* 1. Kartu Identitas Terkunci (Read-Only) */}
          <div
            data-testid="setup-locked-identity-card"
            className="rounded-2xl border border-indigo-200/80 bg-slate-50/90 p-4 sm:p-5"
          >
            <div className="mb-3 flex items-center gap-2 border-b border-slate-200/80 pb-2.5">
              <Lock className="h-4 w-4 shrink-0 text-indigo-800" aria-hidden="true" />
              <h3 className="text-xs font-bold uppercase tracking-wide text-indigo-950">
                Identitas Guru Terkunci (Read-Only)
              </h3>
            </div>

            <dl className="grid grid-cols-1 gap-x-5 gap-y-2.5 text-sm sm:grid-cols-2">
              {identityRows.map((item) => (
                <div key={item.label} className="min-w-0">
                  <dt className="text-[11px] font-medium text-slate-500">
                    {item.label}
                  </dt>
                  <dd
                    className={`mt-0.5 break-words text-sm font-semibold text-slate-900 ${
                      item.tabular ? 'tabular-nums' : ''
                    }`}
                  >
                    {item.value}
                  </dd>
                </div>
              ))}
            </dl>

            <p className="mt-3.5 border-t border-slate-200/80 pt-2.5 text-[11px] leading-relaxed text-slate-500">
              Data identitas di atas dikunci oleh Admin. Hubungi Admin jika terdapat kekeliruan penulisan.
            </p>
          </div>

          {/* 2. Input Wajib: Alokasi JP per Minggu */}
          <div className="rounded-2xl border border-emerald-200/85 bg-emerald-50/45 p-4 sm:p-5">
            <label
              htmlFor="setup-jp-per-week"
              className="inline-flex items-center gap-2 text-sm font-bold text-slate-900"
            >
              <Clock className="h-4 w-4 text-emerald-700" aria-hidden="true" />
              <span>
                Alokasi JP per Minggu <span className="text-red-600">*</span>
              </span>
            </label>

            <div className="mt-3 flex flex-wrap items-center gap-2">
              {QUICK_JP_OPTIONS.map((jp) => {
                const active = isJpValid && parsedJp === jp;
                return (
                  <button
                    key={jp}
                    type="button"
                    disabled={isSaving}
                    onClick={() => {
                      setJpInput(String(jp));
                      setErrorMsg(null);
                    }}
                    className={`rounded-xl border px-3.5 py-2 text-xs font-semibold tabular-nums transition-colors whitespace-nowrap sm:text-sm ${
                      active
                        ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                        : 'border-slate-300 bg-white text-slate-700 hover:border-indigo-400 hover:text-indigo-900'
                    }`}
                  >
                    {jp} JP
                  </button>
                );
              })}

              <div className="flex items-center gap-2">
                <input
                  id="setup-jp-per-week"
                  data-testid="setup-input-jp-week"
                  aria-label="Alokasi JP per Minggu (1 sampai 12)"
                  type="number"
                  min={1}
                  max={12}
                  step={1}
                  required
                  disabled={isSaving}
                  value={jpInput}
                  onChange={(e) => {
                    setJpInput(e.target.value);
                    setErrorMsg(null);
                  }}
                  placeholder="1–12"
                  className="w-24 rounded-xl border border-slate-300 bg-white px-3 py-2 text-center text-sm font-bold tabular-nums text-slate-900 placeholder:font-normal placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                />
                <span className="text-xs font-medium text-slate-600">
                  JP / minggu
                </span>
              </div>
            </div>

            <p className="mt-2.5 text-xs leading-relaxed text-slate-600">
              Angka ini akan otomatis mengisi Alokasi JP per Minggu di menu CP–TP–ATP, Prota/Promes, dan menjadi dasar perhitungan jumlah pertemuan pada RPPM.
            </p>
          </div>

          {/* 3. Pilihan Edisi Kurikulum & Urutan Bab */}
          <div
            data-testid="setup-curriculum-edition-section"
            className="rounded-2xl border border-indigo-200/85 bg-indigo-50/45 p-4 sm:p-5"
          >
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <BookMarked className="h-4 w-4 text-indigo-700" aria-hidden="true" />
              <span>Edisi Kurikulum &amp; Urutan Bab</span>
            </div>
            <p className="mt-1 text-xs leading-relaxed text-slate-600">
              Pilih edisi acuan daftar Bab yang digunakan sekolah Anda. Pilihan ini dapat diubah kapan saja di setiap tab.
            </p>

            <div className="mt-3 grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              <button
                type="button"
                data-testid="setup-edition-cp-baru"
                disabled={isSaving}
                aria-pressed={selectedEdition === 'cp_baru'}
                onClick={() => setSelectedEdition('cp_baru')}
                className={`relative rounded-xl border p-3.5 text-left transition-all cursor-pointer disabled:cursor-not-allowed ${
                  selectedEdition === 'cp_baru'
                    ? 'border-indigo-700 bg-white ring-2 ring-indigo-700/15 shadow-xs'
                    : 'border-slate-300/90 bg-white/80 hover:border-indigo-400'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <span className="text-xs font-bold text-indigo-950 sm:text-sm">
                    CP Baru (2023–2026) · Rekomendasi
                  </span>
                  {selectedEdition === 'cp_baru' && (
                    <CheckCircle2
                      className="h-4 w-4 shrink-0 text-indigo-700"
                      aria-hidden="true"
                    />
                  )}
                </div>
                <p className="mt-1 text-[11px] leading-relaxed text-slate-600">
                  Urutan Bab terbaru sesuai SK 046/2025 &amp; Pembaruan PAI 2026.
                </p>
              </button>

              <button
                type="button"
                data-testid="setup-edition-cp-lama"
                disabled={isSaving}
                aria-pressed={selectedEdition === 'cp_lama'}
                onClick={() => setSelectedEdition('cp_lama')}
                className={`relative rounded-xl border p-3.5 text-left transition-all cursor-pointer disabled:cursor-not-allowed ${
                  selectedEdition === 'cp_lama'
                    ? 'border-amber-600 bg-white ring-2 ring-amber-600/15 shadow-xs'
                    : 'border-slate-300/90 bg-white/80 hover:border-amber-400'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <span className="text-xs font-bold text-slate-900 sm:text-sm">
                    CP Lama (2021)
                  </span>
                  {selectedEdition === 'cp_lama' && (
                    <CheckCircle2
                      className="h-4 w-4 shrink-0 text-amber-600"
                      aria-hidden="true"
                    />
                  )}
                </div>
                <p className="mt-1 text-[11px] leading-relaxed text-slate-600">
                  Urutan Bab edisi 2021/2022 untuk sekolah yang masih memakai acuan lama.
                </p>
              </button>
            </div>
          </div>

          {/* 4. Tempat & Tanggal Cetak (Di Atas Tanda Tangan Guru) */}
          <div
            ref={printSectionRef}
            data-testid="setup-print-signature-section"
            className="rounded-2xl border border-slate-200/90 bg-slate-50/85 p-4 sm:p-5"
          >
            <div className="flex items-center gap-2 text-sm font-bold text-slate-900">
              <CalendarDays className="h-4 w-4 text-indigo-700" aria-hidden="true" />
              <span>Tempat &amp; Tanggal Cetak (Di Atas Tanda Tangan Guru)</span>
            </div>
            <p className="mt-1 text-xs leading-relaxed text-slate-600">
              Otomatis dicetak di atas tanda tangan Guru Mata Pelajaran pada RPPM, CP–TP–ATP, Prota/Promes, dan Paket Asesmen.
            </p>

            <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label
                  htmlFor="setup-print-city"
                  className="mb-1 inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700"
                >
                  <MapPin className="h-3.5 w-3.5 text-indigo-700" aria-hidden="true" />
                  <span>Tempat / Kota Cetak</span>
                </label>
                <input
                  ref={printCityFieldRef}
                  id="setup-print-city"
                  data-testid="setup-input-print-city"
                  type="text"
                  maxLength={80}
                  disabled={isSaving}
                  value={printCityInput}
                  onChange={(e) => setPrintCityInput(e.target.value)}
                  placeholder="Contoh: Kota Pasuruan"
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                />
              </div>

              <div>
                <div className="mb-1 flex items-center justify-between gap-2">
                  <label
                    htmlFor="setup-print-date"
                    className="text-xs font-semibold text-slate-700"
                  >
                    Tanggal Cetak{' '}
                    <span className="font-normal text-slate-500">(Opsional)</span>
                  </label>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      data-testid="setup-btn-print-today"
                      disabled={isSaving}
                      onClick={() => setPrintDateInput(getTodayIsoDate())}
                      className="text-[11px] font-semibold text-indigo-700 transition-colors hover:text-indigo-900 hover:underline whitespace-nowrap cursor-pointer"
                    >
                      Hari Ini
                    </button>
                    {printDateInput && (
                      <>
                        <span className="text-slate-300" aria-hidden="true">·</span>
                        <button
                          type="button"
                          data-testid="setup-btn-print-auto"
                          disabled={isSaving}
                          onClick={() => setPrintDateInput('')}
                          className="text-[11px] font-medium text-slate-500 transition-colors hover:text-slate-800 hover:underline whitespace-nowrap cursor-pointer"
                        >
                          Otomatis
                        </button>
                      </>
                    )}
                  </div>
                </div>
                <input
                  id="setup-print-date"
                  data-testid="setup-input-print-date"
                  type="date"
                  disabled={isSaving}
                  value={printDateInput}
                  onChange={(e) => setPrintDateInput(e.target.value)}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                />
              </div>
            </div>

            <div
              data-testid="setup-print-preview"
              className="mt-3 rounded-xl border border-indigo-200/80 bg-white px-3.5 py-2.5 text-xs text-slate-700"
            >
              <span className="text-[11px] font-medium text-slate-500">
                Pratinjau di atas tanda tangan:
              </span>
              <p className="mt-0.5 text-sm font-semibold text-slate-900">
                {previewSignatureLine}
              </p>
              <p className="text-[11px] text-slate-600">Guru Mata Pelajaran,</p>
            </div>
          </div>

          </div>

          {/* 5. Sticky Footer: Tombol Utama SIMPAN (+ Batal bila dibuka ulang secara opsional) */}
          <div className="shrink-0 border-t border-slate-200/90 bg-slate-50/90 px-6 py-3.5 sm:px-7">
            <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-end">
              {!isMandatory && onClose && (
                <button
                  type="button"
                  data-testid="setup-btn-cancel"
                  disabled={isSaving}
                  onClick={onClose}
                  className="inline-flex items-center justify-center rounded-xl border border-slate-300 bg-white px-5 py-2.5 text-sm font-semibold text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-55 sm:w-auto"
                >
                  Batal
                </button>
              )}
              <button
                type="submit"
                data-testid="setup-btn-save"
                disabled={!isJpValid || isSaving}
                className={`inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-2.5 text-sm font-bold tracking-wide text-white shadow-md shadow-indigo-950/15 transition-all hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-55 ${
                  isMandatory ? 'w-full' : 'w-full sm:w-auto'
                }`}
              >
                {isSaving ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    <span>Menyimpan...</span>
                  </>
                ) : (
                  <>
                    <Save className="h-4 w-4" aria-hidden="true" />
                    <span>SIMPAN</span>
                  </>
                )}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
}
