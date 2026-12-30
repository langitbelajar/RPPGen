import { useState, type FormEvent } from 'react';
import {
  CalendarDays,
  Check,
  Clock,
  Loader2,
  MapPin,
  Monitor,
  Plus,
  Save,
  X,
} from 'lucide-react';
import type { SchoolProfile } from '../types';
import {
  DEVICE_POLICY_OPTIONS,
  INTERNET_OPTIONS,
  PROJECTOR_OPTIONS,
  QUICK_CONTEXT_TAGS,
  REGION_TYPE_OPTIONS,
  formatContextTagLabel,
  formatSignaturePlaceAndDate,
  getTodayIsoDate,
  mergeSchoolProfilePreservingMeta,
  normalizeCustomTag,
  normalizePrintCity,
  normalizePrintDateIso,
} from '../utils/helpers';

interface SchoolProfileTabProps {
  profile: SchoolProfile;
  onSave: (profile: SchoolProfile) => Promise<void>;
}

export function SchoolProfileTab({ profile, onSave }: SchoolProfileTabProps) {
  const [formState, setFormState] = useState<SchoolProfile>(profile);
  const [customTagInput, setCustomTagInput] = useState('');
  const [isSaving, setIsSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const quickTagValues = new Set(QUICK_CONTEXT_TAGS.map((t) => t.value));
  const customTags = formState.environment.local_context_tags.filter(
    (tag) => !quickTagValues.has(tag),
  );

  function toggleTag(tagValue: string) {
    setFormState((prev) => {
      const exists = prev.environment.local_context_tags.includes(tagValue);
      const nextTags = exists
        ? prev.environment.local_context_tags.filter((t) => t !== tagValue)
        : [...prev.environment.local_context_tags, tagValue];
      return {
        ...prev,
        environment: {
          ...prev.environment,
          local_context_tags: nextTags,
        },
      };
    });
  }

  function handleAddCustomTag() {
    const normalized = normalizeCustomTag(customTagInput);
    if (!normalized) return;
    setFormState((prev) => {
      if (prev.environment.local_context_tags.includes(normalized)) {
        return prev;
      }
      return {
        ...prev,
        environment: {
          ...prev.environment,
          local_context_tags: [...prev.environment.local_context_tags, normalized],
        },
      };
    });
    setCustomTagInput('');
  }

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setErrorMsg(null);

    const jpDuration = Number(formState.school_culture.jp_duration_minutes);
    if (!Number.isFinite(jpDuration) || jpDuration < 15 || jpDuration > 120) {
      setErrorMsg('Durasi 1 JP harus berada antara 15 hingga 120 menit.');
      return;
    }

    setIsSaving(true);
    try {
      await onSave(
        mergeSchoolProfilePreservingMeta(profile, {
          environment: {
            ...formState.environment,
            local_wisdom_notes: formState.environment.local_wisdom_notes.trim(),
          },
          infrastructure: formState.infrastructure,
          school_culture: {
            jp_duration_minutes: Math.round(jpDuration),
          },
          print_city: normalizePrintCity(formState.print_city),
          print_date: normalizePrintDateIso(formState.print_date),
        }),
      );
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal menyimpan karakter sekolah.',
      );
    } finally {
      setIsSaving(false);
    }
  }

  return (
    <form onSubmit={handleSubmit} className="animate-fade-in space-y-8">
      <div className="flex flex-col gap-1 border-b border-slate-200 pb-5 sm:flex-row sm:items-end sm:justify-between">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Kondisi Sarana & Lingkungan Belajar
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Atur tipologi wilayah, konteks lokal, ketersediaan sarana kelas, dan durasi JP agar skenario RPPM benar-benar realistis di kelas Anda.
          </p>
        </div>
      </div>

      {errorMsg && (
        <div
          role="alert"
          className="rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
        >
          {errorMsg}
        </div>
      )}

      {/* Bagian 1: Lingkungan & Konteks Lokal */}
      <section className="glass-panel rounded-2xl p-5 sm:p-7">
        <div className="mb-5 flex items-center gap-2.5">
          <MapPin className="h-5 w-5 text-indigo-800" aria-hidden="true" />
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Lingkungan & Konteks Lokal Sekolah
            </h2>
            <p className="text-xs text-slate-500">
              Digunakan untuk merancang contoh masalah dan studi kasus kontekstual bagi murid.
            </p>
          </div>
        </div>

        <fieldset className="mb-6">
          <legend className="mb-2.5 text-sm font-medium text-slate-800">
            Karakteristik Wilayah Sekolah
          </legend>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {REGION_TYPE_OPTIONS.map((option) => {
              const isSelected = formState.environment.region_type === option.value;
              return (
                <label
                  key={option.value}
                  className={`flex cursor-pointer items-start gap-3 rounded-xl border p-3.5 transition-all duration-150 ${
                    isSelected
                      ? 'border-indigo-900 bg-indigo-50/60 shadow-xs'
                      : 'border-slate-200 bg-white hover:-translate-y-0.5 hover:border-indigo-300'
                  }`}
                >
                  <input
                    type="radio"
                    name="region_type"
                    value={option.value}
                    checked={isSelected}
                    onChange={() =>
                      setFormState((prev) => ({
                        ...prev,
                        environment: {
                          ...prev.environment,
                          region_type: option.value,
                        },
                      }))
                    }
                    className="mt-1 h-4 w-4 accent-indigo-900"
                  />
                  <div>
                    <div className="text-sm font-semibold text-slate-900">{option.label}</div>
                    <div className="mt-0.5 text-xs leading-relaxed text-slate-600">
                      {option.description}
                    </div>
                  </div>
                </label>
              );
            })}
          </div>
        </fieldset>

        {/* Quick Context Tags */}
        <div className="mb-6">
          <p className="mb-2 text-sm font-medium text-slate-800">
            Potensi & Konteks Sekitar Sekolah
          </p>
          <p className="mb-3 text-xs text-slate-500">
            Klik satu atau beberapa konteks yang dekat dengan keseharian murid, atau tambahkan tag baru di bawah.
          </p>

          <div className="flex flex-wrap gap-2">
            {QUICK_CONTEXT_TAGS.map((tag) => {
              const isSelected = formState.environment.local_context_tags.includes(tag.value);
              return (
                <button
                  key={tag.value}
                  type="button"
                  onClick={() => toggleTag(tag.value)}
                  aria-pressed={isSelected}
                  className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap sm:text-sm ${
                    isSelected
                      ? 'border-emerald-700 bg-emerald-700 text-white'
                      : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {isSelected && <Check className="h-3.5 w-3.5" aria-hidden="true" />}
                  <span>{tag.label}</span>
                </button>
              );
            })}

            {customTags.map((tag) => (
              <button
                key={tag}
                type="button"
                onClick={() => toggleTag(tag)}
                aria-label={`Hapus konteks ${formatContextTagLabel(tag)}`}
                className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-700 bg-indigo-50 px-3 py-2 text-xs font-medium text-indigo-900 transition-colors hover:bg-indigo-100 whitespace-nowrap sm:text-sm"
              >
                <span>{formatContextTagLabel(tag)}</span>
                <X className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            ))}
          </div>

          <div className="mt-3 flex flex-col gap-2 sm:flex-row sm:max-w-md">
            <label htmlFor="custom-context-tag" className="sr-only">
              Tambah konteks lokal lainnya
            </label>
            <input
              id="custom-context-tag"
              type="text"
              value={customTagInput}
              onChange={(e) => setCustomTagInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  handleAddCustomTag();
                }
              }}
              placeholder="Tambah konteks sendiri (misal: wisata sungai, batik)"
              className="flex-1 rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
            />
            <button
              type="button"
              onClick={handleAddCustomTag}
              className="inline-flex items-center justify-center gap-1.5 rounded-xl border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap"
            >
              <Plus className="h-4 w-4" aria-hidden="true" />
              <span>Tambah Tag</span>
            </button>
          </div>
        </div>

        {/* Local Wisdom Notes */}
        <div>
          <label
            htmlFor="local-wisdom-notes"
            className="mb-1.5 block text-sm font-medium text-slate-800"
          >
            Catatan Singkat Lingkungan & Kearifan Lokal Sekolah
          </label>
          <textarea
            id="local-wisdom-notes"
            rows={3}
            value={formState.environment.local_wisdom_notes}
            onChange={(e) =>
              setFormState((prev) => ({
                ...prev,
                environment: {
                  ...prev.environment,
                  local_wisdom_notes: e.target.value,
                },
              }))
            }
            placeholder="Contoh: Sekolah berada dekat sentra kerajinan gerabah dan aliran sungai utama; mayoritas orang tua murid bekerja sebagai petani dan pedagang pasar."
            className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
          />
        </div>
      </section>

      {/* Bagian 2: Sarana & Kebijakan Gawai */}
      <section className="glass-panel rounded-2xl p-5 sm:p-7">
        <div className="mb-5 flex items-center gap-2.5">
          <Monitor className="h-5 w-5 text-indigo-800" aria-hidden="true" />
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Ketersediaan Sarana Kelas & Kebijakan Gawai
            </h2>
            <p className="text-xs text-slate-500">
              Menjaga agar skenario pembelajaran realistis tanpa bergantung pada fasilitas yang tidak tersedia.
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-6 lg:grid-cols-3">
          {/* Proyektor */}
          <fieldset className="space-y-2.5">
            <legend className="text-sm font-medium text-slate-800">
              Ketersediaan Proyektor / LCD
            </legend>
            {PROJECTOR_OPTIONS.map((opt) => {
              const selected =
                formState.infrastructure.projector_availability === opt.value;
              return (
                <label
                  key={opt.value}
                  className={`flex cursor-pointer items-start gap-2.5 rounded-xl border p-3 transition-colors ${
                    selected
                      ? 'border-indigo-800 bg-indigo-50/50'
                      : 'border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <input
                    type="radio"
                    name="projector_availability"
                    value={opt.value}
                    checked={selected}
                    onChange={() =>
                      setFormState((prev) => ({
                        ...prev,
                        infrastructure: {
                          ...prev.infrastructure,
                          projector_availability: opt.value,
                        },
                      }))
                    }
                    className="mt-1 h-4 w-4 accent-indigo-900"
                  />
                  <div>
                    <div className="text-sm font-medium text-slate-900">{opt.label}</div>
                    <div className="text-xs text-slate-500">{opt.hint}</div>
                  </div>
                </label>
              );
            })}
          </fieldset>

          {/* Internet */}
          <fieldset className="space-y-2.5">
            <legend className="text-sm font-medium text-slate-800">
              Akses Internet di Ruang Kelas
            </legend>
            {INTERNET_OPTIONS.map((opt) => {
              const selected =
                formState.infrastructure.internet_in_classroom === opt.value;
              return (
                <label
                  key={opt.value}
                  className={`flex cursor-pointer items-start gap-2.5 rounded-xl border p-3 transition-colors ${
                    selected
                      ? 'border-indigo-800 bg-indigo-50/50'
                      : 'border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <input
                    type="radio"
                    name="internet_in_classroom"
                    value={opt.value}
                    checked={selected}
                    onChange={() =>
                      setFormState((prev) => ({
                        ...prev,
                        infrastructure: {
                          ...prev.infrastructure,
                          internet_in_classroom: opt.value,
                        },
                      }))
                    }
                    className="mt-1 h-4 w-4 accent-indigo-900"
                  />
                  <div>
                    <div className="text-sm font-medium text-slate-900">{opt.label}</div>
                    <div className="text-xs text-slate-500">{opt.hint}</div>
                  </div>
                </label>
              );
            })}
          </fieldset>

          {/* Kebijakan Gawai Murid */}
          <fieldset className="space-y-2.5">
            <legend className="text-sm font-medium text-slate-800">
              Kebijakan Gawai / HP Murid
            </legend>
            {DEVICE_POLICY_OPTIONS.map((opt) => {
              const selected =
                formState.infrastructure.student_device_policy === opt.value;
              return (
                <label
                  key={opt.value}
                  className={`flex cursor-pointer items-start gap-2.5 rounded-xl border p-3 transition-colors ${
                    selected
                      ? 'border-indigo-800 bg-indigo-50/50'
                      : 'border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <input
                    type="radio"
                    name="student_device_policy"
                    value={opt.value}
                    checked={selected}
                    onChange={() =>
                      setFormState((prev) => ({
                        ...prev,
                        infrastructure: {
                          ...prev.infrastructure,
                          student_device_policy: opt.value,
                        },
                      }))
                    }
                    className="mt-1 h-4 w-4 accent-indigo-900"
                  />
                  <div>
                    <div className="text-sm font-medium text-slate-900">{opt.label}</div>
                    <div className="text-xs text-slate-500">{opt.hint}</div>
                  </div>
                </label>
              );
            })}
          </fieldset>
        </div>
      </section>

      {/* Bagian 3: Budaya & Durasi Jam Pelajaran */}
      <section className="glass-panel rounded-2xl p-5 sm:p-7">
        <div className="mb-4 flex items-center gap-2.5">
          <Clock className="h-5 w-5 text-indigo-800" aria-hidden="true" />
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Durasi Jam Pelajaran (JP)
            </h2>
            <p className="text-xs text-slate-500">
              Standar SMP di Indonesia umumnya 40 menit per 1 JP. Otomatis dipakai untuk menghitung total menit pertemuan.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <label htmlFor="jp-duration" className="text-sm font-medium text-slate-700">
            Durasi 1 JP (menit):
          </label>
          <input
            id="jp-duration"
            type="number"
            min={15}
            max={120}
            value={formState.school_culture.jp_duration_minutes}
            onChange={(e) =>
              setFormState((prev) => ({
                ...prev,
                school_culture: {
                  jp_duration_minutes: Number(e.target.value),
                },
              }))
            }
            className="w-28 rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
          />
          <span className="text-sm text-slate-500">menit per JP</span>
        </div>
      </section>

      {/* Bagian 4: Tempat & Tanggal Cetak Dokumen (Di Atas Tanda Tangan Guru) */}
      <section
        data-testid="school-print-signature-section"
        className="glass-panel rounded-2xl p-5 sm:p-7"
      >
        <div className="mb-5 flex items-center gap-2.5">
          <CalendarDays className="h-5 w-5 text-indigo-800" aria-hidden="true" />
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Tempat &amp; Tanggal Cetak (Di Atas Tanda Tangan Guru)
            </h2>
            <p className="text-xs text-slate-500">
              Otomatis tampil di atas kolom tanda tangan Guru Mata Pelajaran pada RPPM, CP–TP–ATP, Prota/Promes, dan Paket Asesmen (pratinjau, Word, &amp; Excel).
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          <div>
            <label
              htmlFor="school-print-city"
              className="mb-1.5 block text-sm font-medium text-slate-800"
            >
              Tempat / Kota Cetak
            </label>
            <input
              id="school-print-city"
              data-testid="school-input-print-city"
              type="text"
              maxLength={80}
              value={formState.print_city ?? ''}
              onChange={(e) =>
                setFormState((prev) => ({
                  ...prev,
                  print_city: e.target.value,
                }))
              }
              placeholder="Contoh: Kota Pasuruan"
              className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
            />
          </div>

          <div>
            <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
              <label
                htmlFor="school-print-date"
                className="text-sm font-medium text-slate-800"
              >
                Tanggal Cetak{' '}
                <span className="text-xs font-normal text-slate-500">(Kosongkan = otomatis hari ini)</span>
              </label>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setFormState((prev) => ({
                      ...prev,
                      print_date: getTodayIsoDate(),
                    }))
                  }
                  className="text-xs font-semibold text-indigo-700 transition-colors hover:text-indigo-900 hover:underline whitespace-nowrap cursor-pointer"
                >
                  Hari Ini
                </button>
                {formState.print_date && (
                  <>
                    <span className="text-slate-300" aria-hidden="true">·</span>
                    <button
                      type="button"
                      onClick={() =>
                        setFormState((prev) => ({
                          ...prev,
                          print_date: '',
                        }))
                      }
                      className="text-xs font-medium text-slate-500 transition-colors hover:text-slate-800 hover:underline whitespace-nowrap cursor-pointer"
                    >
                      Otomatis
                    </button>
                  </>
                )}
              </div>
            </div>
            <input
              id="school-print-date"
              data-testid="school-input-print-date"
              type="date"
              value={formState.print_date ?? ''}
              onChange={(e) =>
                setFormState((prev) => ({
                  ...prev,
                  print_date: e.target.value,
                }))
              }
              className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
            />
          </div>
        </div>

        <div
          data-testid="school-print-preview"
          className="mt-4 rounded-xl border border-indigo-200/80 bg-indigo-50/50 px-4 py-3 text-xs text-slate-700"
        >
          <p className="font-medium text-slate-500">Pratinjau di atas tanda tangan:</p>
          <p className="mt-1 text-sm font-semibold text-slate-900">
            {formatSignaturePlaceAndDate({
              print_city: formState.print_city,
              print_date: formState.print_date,
            })}
          </p>
          <p className="text-xs text-slate-700">Guru Mata Pelajaran,</p>
        </div>
      </section>

      <div className="flex justify-end pt-1">
        <button
          type="submit"
          disabled={isSaving}
          className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-950 px-6 py-3 text-sm font-semibold text-white shadow-sm transition-all duration-200 hover:-translate-y-0.5 hover:bg-indigo-900 hover:shadow-md focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-950 focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-65 whitespace-nowrap"
        >
          {isSaving ? (
            <>
              <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              <span>Menyimpan...</span>
            </>
          ) : (
            <>
              <Save className="h-4 w-4" aria-hidden="true" />
              <span>Simpan Kondisi Sarana & Lingkungan</span>
            </>
          )}
        </button>
      </div>
    </form>
  );
}
