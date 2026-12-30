import { useEffect, useState, type FormEvent } from 'react';
import { createPortal } from 'react-dom';
import { AlertTriangle, CheckCircle2, Loader2, Plus, Scale, X } from 'lucide-react';
import type { Classroom, ClassroomPayload, DominantVibe } from '../types';
import {
  DOMINANT_VIBE_OPTIONS,
  SPECIAL_NEEDS_SUGGESTIONS,
  balanceReadinessTo100,
  getReadinessTotal,
  isReadinessValid,
} from '../utils/helpers';

interface ClassroomModalProps {
  initialClassroom: Classroom | null;
  onClose: () => void;
  onSave: (payload: ClassroomPayload) => Promise<void>;
}

export function ClassroomModal({
  initialClassroom,
  onClose,
  onSave,
}: ClassroomModalProps) {
  const isEditing = Boolean(initialClassroom);

  const [gradeLevel, setGradeLevel] = useState<7 | 8 | 9>(
    initialClassroom?.grade_level ?? 7,
  );
  const [name, setName] = useState(initialClassroom?.name ?? '');
  const [studentCount, setStudentCount] = useState<number>(
    initialClassroom?.student_count ?? 32,
  );
  const [dominantVibe, setDominantVibe] = useState<DominantVibe>(
    initialClassroom?.student_profile.interaction_dynamics.dominant_vibe ??
      'kolaboratif_mandiri',
  );
  const [needsScaffolding, setNeedsScaffolding] = useState<number>(
    initialClassroom?.student_profile.readiness_distribution_pct.needs_scaffolding ?? 30,
  );
  const [onTrack, setOnTrack] = useState<number>(
    initialClassroom?.student_profile.readiness_distribution_pct.on_track ?? 50,
  );
  const [readyForChallenge, setReadyForChallenge] = useState<number>(
    initialClassroom?.student_profile.readiness_distribution_pct.ready_for_challenge ?? 20,
  );
  const [hasSpecialNeeds, setHasSpecialNeeds] = useState<boolean>(
    initialClassroom?.student_profile.special_needs.has_special_needs ?? false,
  );
  const [accommodations, setAccommodations] = useState<string[]>(
    initialClassroom?.student_profile.special_needs.accommodations ?? [],
  );
  const [accommodationInput, setAccommodationInput] = useState('');
  const [isSaving, setIsSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape' && !isSaving) {
        onClose();
      }
    }
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isSaving, onClose]);

  const readinessPct = {
    needs_scaffolding: needsScaffolding,
    on_track: onTrack,
    ready_for_challenge: readyForChallenge,
  };
  const readinessTotal = getReadinessTotal(readinessPct);
  const readinessOk = isReadinessValid(readinessPct);

  function handleAutoBalance() {
    const balanced = balanceReadinessTo100(readinessPct);
    setNeedsScaffolding(balanced.needs_scaffolding);
    setOnTrack(balanced.on_track);
    setReadyForChallenge(balanced.ready_for_challenge);
    setErrorMsg(null);
  }

  function addAccommodation(text: string) {
    const trimmed = text.trim();
    if (!trimmed) return;
    if (!accommodations.includes(trimmed)) {
      setAccommodations((prev) => [...prev, trimmed]);
    }
    setAccommodationInput('');
  }

  function removeAccommodation(item: string) {
    setAccommodations((prev) => prev.filter((a) => a !== item));
  }

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setErrorMsg(null);

    if (!name.trim()) {
      setErrorMsg('Nama rombel wajib diisi (contoh: VIII-A).');
      return;
    }

    if (!Number.isFinite(studentCount) || studentCount < 1 || studentCount > 80) {
      setErrorMsg('Jumlah murid harus antara 1 hingga 80 orang.');
      return;
    }

    if (!readinessOk) {
      setErrorMsg(
        `Total persentase kesiapan murid saat ini ${readinessTotal}%. Pastikan totalnya tepat 100% sebelum menyimpan.`,
      );
      return;
    }

    const cleanedAccommodations = hasSpecialNeeds
      ? accommodationInput.trim()
        ? Array.from(new Set([...accommodations, accommodationInput.trim()]))
        : accommodations
      : [];

    const payload: ClassroomPayload = {
      ...(initialClassroom?.id ? { id: initialClassroom.id } : {}),
      grade_level: gradeLevel,
      name: name.trim(),
      student_count: Math.round(studentCount),
      student_profile: {
        interaction_dynamics: {
          dominant_vibe: dominantVibe,
        },
        readiness_distribution_pct: {
          needs_scaffolding: needsScaffolding,
          on_track: onTrack,
          ready_for_challenge: readyForChallenge,
        },
        special_needs: {
          has_special_needs: hasSpecialNeeds,
          accommodations: cleanedAccommodations,
        },
      },
    };

    setIsSaving(true);
    try {
      await onSave(payload);
      onClose();
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal menyimpan data rombel.',
      );
    } finally {
      setIsSaving(false);
    }
  }

  return createPortal(
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]"
      onClick={(e) => {
        if (e.target === e.currentTarget && !isSaving) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="classroom-modal-title"
        className="animate-fade-in flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-xl"
      >
        {/* Modal Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2
              id="classroom-modal-title"
              className="text-lg font-bold text-slate-900"
            >
              {isEditing ? `Edit Profil Rombel ${initialClassroom?.name}` : 'Tambah Rombel Baru'}
            </h2>
            <p className="text-xs text-slate-500">
              Profil karakter murid membantu menyusun diferensiasi dan skrip aksi guru yang tepat sasaran.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={isSaving}
            aria-label="Tutup formulir rombel"
            className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        {/* Modal Body */}
        <form onSubmit={handleSubmit} className="flex flex-1 flex-col overflow-hidden">
          <div className="flex-1 space-y-6 overflow-y-auto px-6 py-5">
            {errorMsg && (
              <div
                role="alert"
                className="flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
              >
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" aria-hidden="true" />
                <span>{errorMsg}</span>
              </div>
            )}

            {/* Identitas Dasar Rombel */}
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
              <div>
                <label
                  htmlFor="classroom-grade"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Tingkat Kelas
                </label>
                <select
                  id="classroom-grade"
                  value={gradeLevel}
                  onChange={(e) => setGradeLevel(Number(e.target.value) as 7 | 8 | 9)}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                >
                  <option value={7}>Kelas 7 (VII)</option>
                  <option value={8}>Kelas 8 (VIII)</option>
                  <option value={9}>Kelas 9 (IX)</option>
                </select>
              </div>

              <div>
                <label
                  htmlFor="classroom-name"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Nama Rombel
                </label>
                <input
                  id="classroom-name"
                  type="text"
                  required
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  placeholder="Contoh: VIII-A"
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor="classroom-count"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Jumlah Murid
                </label>
                <input
                  id="classroom-count"
                  type="number"
                  min={1}
                  max={80}
                  required
                  value={studentCount}
                  onChange={(e) => setStudentCount(Number(e.target.value))}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>
            </div>

            {/* Dinamika Interaksi Kelas */}
            <fieldset>
              <legend className="mb-2.5 text-sm font-medium text-slate-800">
                Dinamika Interaksi Dominan di Kelas
              </legend>
              <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                {DOMINANT_VIBE_OPTIONS.map((opt) => {
                  const selected = dominantVibe === opt.value;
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
                        name="dominant_vibe"
                        value={opt.value}
                        checked={selected}
                        onChange={() => setDominantVibe(opt.value)}
                        className="mt-1 h-4 w-4 accent-indigo-900"
                      />
                      <div>
                        <div className="text-sm font-semibold text-slate-900">{opt.label}</div>
                        <div className="mt-0.5 text-xs leading-relaxed text-slate-600">
                          {opt.description}
                        </div>
                      </div>
                    </label>
                  );
                })}
              </div>
            </fieldset>

            {/* Distribusi Kesiapan Belajar Murid */}
            <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-4">
              <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Distribusi Kesiapan Belajar Murid
                  </h3>
                  <p className="text-xs text-slate-500">
                    Perkiraan komposisi kesiapan murid di kelas ini (total harus 100%).
                  </p>
                </div>
                <div className="flex items-center gap-2">
                  <span
                    data-testid="readiness-total"
                    className={`inline-flex items-center gap-1 text-xs font-semibold tabular-nums ${
                      readinessOk ? 'text-emerald-700' : 'text-red-700'
                    }`}
                  >
                    {readinessOk ? (
                      <CheckCircle2 className="h-4 w-4" aria-hidden="true" />
                    ) : (
                      <AlertTriangle className="h-4 w-4" aria-hidden="true" />
                    )}
                    Total: {readinessTotal}%
                  </span>
                  {!readinessOk && (
                    <button
                      type="button"
                      onClick={handleAutoBalance}
                      className="inline-flex items-center gap-1 rounded-lg border border-indigo-200 bg-white px-2.5 py-1 text-xs font-medium text-indigo-800 transition-colors hover:bg-indigo-50 whitespace-nowrap"
                    >
                      <Scale className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Seimbangkan ke 100%</span>
                    </button>
                  )}
                </div>
              </div>

              {/* Stacked bar visual */}
              <div className="mb-4 flex h-2.5 w-full overflow-hidden rounded-full bg-slate-200">
                <div
                  className="bg-amber-500 transition-all duration-200"
                  style={{
                    width: `${readinessTotal > 0 ? (needsScaffolding / Math.max(100, readinessTotal)) * 100 : 0}%`,
                  }}
                />
                <div
                  className="bg-indigo-700 transition-all duration-200"
                  style={{
                    width: `${readinessTotal > 0 ? (onTrack / Math.max(100, readinessTotal)) * 100 : 0}%`,
                  }}
                />
                <div
                  className="bg-emerald-600 transition-all duration-200"
                  style={{
                    width: `${readinessTotal > 0 ? (readyForChallenge / Math.max(100, readinessTotal)) * 100 : 0}%`,
                  }}
                />
              </div>

              <div className="space-y-3.5">
                {/* Butuh Pendampingan */}
                <div>
                  <div className="mb-1 flex items-center justify-between text-xs sm:text-sm">
                    <label htmlFor="slider-scaffolding" className="font-medium text-slate-700">
                      Butuh Pendampingan (Scaffolding)
                    </label>
                    <div className="flex items-center gap-1.5">
                      <input
                        id="input-scaffolding"
                        aria-label="Persentase murid butuh pendampingan"
                        type="number"
                        min={0}
                        max={100}
                        value={needsScaffolding}
                        onChange={(e) =>
                          setNeedsScaffolding(Math.max(0, Math.min(100, Number(e.target.value) || 0)))
                        }
                        className="w-16 rounded-lg border border-slate-300 bg-white px-2 py-1 text-right text-xs font-semibold tabular-nums text-slate-900"
                      />
                      <span className="text-xs text-slate-500">%</span>
                    </div>
                  </div>
                  <input
                    id="slider-scaffolding"
                    type="range"
                    min={0}
                    max={100}
                    step={5}
                    value={needsScaffolding}
                    onChange={(e) => setNeedsScaffolding(Number(e.target.value))}
                    className="w-full accent-amber-600"
                  />
                </div>

                {/* Reguler */}
                <div>
                  <div className="mb-1 flex items-center justify-between text-xs sm:text-sm">
                    <label htmlFor="slider-ontrack" className="font-medium text-slate-700">
                      Reguler (On-Track)
                    </label>
                    <div className="flex items-center gap-1.5">
                      <input
                        id="input-ontrack"
                        aria-label="Persentase murid reguler"
                        type="number"
                        min={0}
                        max={100}
                        value={onTrack}
                        onChange={(e) =>
                          setOnTrack(Math.max(0, Math.min(100, Number(e.target.value) || 0)))
                        }
                        className="w-16 rounded-lg border border-slate-300 bg-white px-2 py-1 text-right text-xs font-semibold tabular-nums text-slate-900"
                      />
                      <span className="text-xs text-slate-500">%</span>
                    </div>
                  </div>
                  <input
                    id="slider-ontrack"
                    type="range"
                    min={0}
                    max={100}
                    step={5}
                    value={onTrack}
                    onChange={(e) => setOnTrack(Number(e.target.value))}
                    className="w-full accent-indigo-800"
                  />
                </div>

                {/* Siap Tantangan HOTS */}
                <div>
                  <div className="mb-1 flex items-center justify-between text-xs sm:text-sm">
                    <label htmlFor="slider-challenge" className="font-medium text-slate-700">
                      Siap Tantangan HOTS (Pengayaan)
                    </label>
                    <div className="flex items-center gap-1.5">
                      <input
                        id="input-challenge"
                        aria-label="Persentase murid siap tantangan HOTS"
                        type="number"
                        min={0}
                        max={100}
                        value={readyForChallenge}
                        onChange={(e) =>
                          setReadyForChallenge(Math.max(0, Math.min(100, Number(e.target.value) || 0)))
                        }
                        className="w-16 rounded-lg border border-slate-300 bg-white px-2 py-1 text-right text-xs font-semibold tabular-nums text-slate-900"
                      />
                      <span className="text-xs text-slate-500">%</span>
                    </div>
                  </div>
                  <input
                    id="slider-challenge"
                    type="range"
                    min={0}
                    max={100}
                    step={5}
                    value={readyForChallenge}
                    onChange={(e) => setReadyForChallenge(Number(e.target.value))}
                    className="w-full accent-emerald-700"
                  />
                </div>
              </div>
            </div>

            {/* Kebutuhan Khusus & Akomodasi */}
            <div className="rounded-xl border border-slate-200 p-4">
              <label className="flex cursor-pointer items-start gap-3">
                <input
                  type="checkbox"
                  checked={hasSpecialNeeds}
                  onChange={(e) => setHasSpecialNeeds(e.target.checked)}
                  className="mt-1 h-4 w-4 rounded accent-indigo-900"
                />
                <div>
                  <span className="block text-sm font-semibold text-slate-900">
                    Terdapat Murid dengan Kebutuhan Akomodasi Khusus
                  </span>
                  <span className="block text-xs text-slate-500">
                    Aktifkan jika ada murid di rombel ini yang memerlukan penyesuaian akses, waktu, atau pendampingan khusus.
                  </span>
                </div>
              </label>

              {hasSpecialNeeds && (
                <div className="mt-4 space-y-3 border-t border-slate-100 pt-4">
                  <div>
                    <label
                      htmlFor="accommodation-input"
                      className="mb-1.5 block text-xs font-medium text-slate-700"
                    >
                      Tambahkan Bentuk Akomodasi
                    </label>
                    <div className="flex gap-2">
                      <input
                        id="accommodation-input"
                        type="text"
                        value={accommodationInput}
                        onChange={(e) => setAccommodationInput(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            addAccommodation(accommodationInput);
                          }
                        }}
                        placeholder="Contoh: Lembar kerja dengan huruf lebih besar & instruksi bertahap"
                        className="flex-1 rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                      />
                      <button
                        type="button"
                        onClick={() => addAccommodation(accommodationInput)}
                        className="inline-flex items-center gap-1 rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                      >
                        <Plus className="h-4 w-4" aria-hidden="true" />
                        <span>Tambah</span>
                      </button>
                    </div>
                  </div>

                  {/* Quick Suggestions */}
                  <div className="flex flex-wrap gap-1.5">
                    {SPECIAL_NEEDS_SUGGESTIONS.filter(
                      (s) => !accommodations.includes(s),
                    ).map((suggestion) => (
                      <button
                        key={suggestion}
                        type="button"
                        onClick={() => addAccommodation(suggestion)}
                        className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-left text-xs text-slate-600 transition-colors hover:border-indigo-300 hover:bg-indigo-50 hover:text-indigo-900"
                      >
                        + {suggestion}
                      </button>
                    ))}
                  </div>

                  {accommodations.length > 0 && (
                    <ul className="space-y-1.5">
                      {accommodations.map((item) => (
                        <li
                          key={item}
                          className="flex items-center justify-between gap-2 rounded-lg border border-indigo-100 bg-indigo-50/50 px-3 py-2 text-xs text-slate-800"
                        >
                          <span>{item}</span>
                          <button
                            type="button"
                            onClick={() => removeAccommodation(item)}
                            aria-label={`Hapus akomodasi ${item}`}
                            className="rounded p-0.5 text-slate-400 hover:bg-white hover:text-red-600"
                          >
                            <X className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              )}
            </div>
          </div>

          {/* Modal Footer */}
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
              disabled={isSaving || !readinessOk}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-55 whitespace-nowrap"
            >
              {isSaving ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>Menyimpan...</span>
                </>
              ) : (
                <span>{isEditing ? 'Simpan Perubahan' : 'Simpan Rombel'}</span>
              )}
            </button>
          </div>
        </form>
      </div>
    </div>,
    document.body,
  );
}
