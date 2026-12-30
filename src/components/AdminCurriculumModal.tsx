import { useEffect, useState, type FormEvent } from 'react';
import { createPortal } from 'react-dom';
import { AlertCircle, Loader2, Plus, Trash2, X } from 'lucide-react';
import type {
  CurriculumEdition,
  CurriculumMasterItem,
  CurriculumMasterPayload,
  SemesterType,
} from '../types';
import {
  SMP_SUBJECT_OPTIONS,
  normalizeCurriculumEdition,
  parseChapterLines,
} from '../utils/helpers';

interface AdminCurriculumModalProps {
  initialItem: CurriculumMasterItem | null;
  defaultSemester: SemesterType;
  onClose: () => void;
  onSave: (payload: CurriculumMasterPayload) => Promise<void>;
}

const OTHER_SUBJECT_VALUE = '__OTHER__';

export function AdminCurriculumModal({
  initialItem,
  defaultSemester,
  onClose,
  onSave,
}: AdminCurriculumModalProps) {
  const isEditing = Boolean(initialItem);
  const initialSubjectInList =
    !initialItem?.subject_area ||
    SMP_SUBJECT_OPTIONS.includes(initialItem.subject_area);

  const [subjectChoice, setSubjectChoice] = useState<string>(
    initialItem
      ? initialSubjectInList
        ? initialItem.subject_area || SMP_SUBJECT_OPTIONS[0]
        : OTHER_SUBJECT_VALUE
      : SMP_SUBJECT_OPTIONS[0],
  );
  const [customSubject, setCustomSubject] = useState(
    initialItem && !initialSubjectInList ? initialItem.subject_area : '',
  );
  const [gradeLevel, setGradeLevel] = useState<7 | 8 | 9>(
    initialItem?.grade_level ?? 7,
  );
  const [semester, setSemester] = useState<SemesterType>(
    initialItem?.semester ?? defaultSemester,
  );
  const [curriculumEdition, setCurriculumEdition] = useState<CurriculumEdition>(() =>
    normalizeCurriculumEdition(initialItem?.curriculum_edition),
  );
  const [elemen, setElemen] = useState(initialItem?.elemen ?? '');
  const [cpText, setCpText] = useState(initialItem?.cp_text ?? '');
  const [chapters, setChapters] = useState<string[]>(initialItem?.chapters ?? []);
  const [chapterInput, setChapterInput] = useState('');
  const [isSaving, setIsSaving] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape' && !isSaving) onClose();
    }
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isSaving, onClose]);

  function handleAddChapters() {
    if (!chapterInput.trim()) return;
    setChapters((prev) => parseChapterLines(chapterInput, prev));
    setChapterInput('');
    if (errorMsg) setErrorMsg(null);
  }

  function handleRemoveChapter(index: number) {
    setChapters((prev) => prev.filter((_, idx) => idx !== index));
  }

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setErrorMsg(null);

    const resolvedSubject =
      subjectChoice === OTHER_SUBJECT_VALUE
        ? customSubject.trim()
        : subjectChoice.trim();

    // Auto-include any pending text typed in chapterInput if Admin forgot to click "+ Tambah Bab"
    const finalChapters = chapterInput.trim()
      ? parseChapterLines(chapterInput, chapters)
      : chapters;

    if (!resolvedSubject) {
      setErrorMsg('Mata Pelajaran wajib dipilih atau diisi.');
      return;
    }
    if (cpText.trim().length < 10) {
      setErrorMsg('Teks Capaian Pembelajaran (CP) wajib diisi minimal 10 karakter.');
      return;
    }
    if (finalChapters.length === 0) {
      setErrorMsg('Tambahkan minimal satu Bab pembelajaran.');
      return;
    }

    setIsSaving(true);
    try {
      await onSave({
        ...(initialItem?.id ? { id: initialItem.id } : {}),
        subject_area: resolvedSubject,
        grade_level: gradeLevel,
        semester,
        curriculum_edition: curriculumEdition,
        elemen: elemen.trim(),
        cp_text: cpText.trim(),
        chapters: finalChapters,
      });
      onClose();
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal menyimpan data CP & Bab.',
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
        aria-labelledby="curriculum-modal-title"
        className="animate-fade-in flex max-h-[92vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl"
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <p className="text-xs font-semibold text-emerald-700">
              Master Kurikulum SMP (Fase D)
            </p>
            <h2
              id="curriculum-modal-title"
              className="text-lg font-bold text-slate-900"
            >
              {isEditing ? 'Edit CP & Daftar Bab' : 'Tambah CP & Daftar Bab'}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={isSaving}
            aria-label="Tutup formulir CP dan Bab"
            className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        {/* Body */}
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

            <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
              <div className="sm:col-span-3">
                <label
                  htmlFor="cp-subject"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Mata Pelajaran <span className="text-red-600">*</span>
                </label>
                <select
                  id="cp-subject"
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
                    id="cp-custom-subject"
                    aria-label="Ketik nama mata pelajaran lainnya"
                    type="text"
                    required
                    value={customSubject}
                    onChange={(e) => setCustomSubject(e.target.value)}
                    placeholder="Ketik nama mata pelajaran"
                    className="mt-2 block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                )}
              </div>

              <div>
                <label
                  htmlFor="cp-grade"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Kelas
                </label>
                <select
                  id="cp-grade"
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
                  htmlFor="cp-semester"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Semester
                </label>
                <select
                  id="cp-semester"
                  value={semester}
                  onChange={(e) => setSemester(e.target.value as SemesterType)}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                >
                  <option value="Ganjil">Ganjil</option>
                  <option value="Genap">Genap</option>
                </select>
              </div>

              <div>
                <label
                  htmlFor="cp-edition"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Edisi Kurikulum <span className="text-red-600">*</span>
                </label>
                <select
                  id="cp-edition"
                  data-testid="cp-edition-select"
                  value={curriculumEdition}
                  onChange={(e) =>
                    setCurriculumEdition(normalizeCurriculumEdition(e.target.value))
                  }
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                >
                  <option value="cp_baru">CP Baru (2023–2026)</option>
                  <option value="cp_lama">CP Lama (2021)</option>
                </select>
              </div>

              <div className="sm:col-span-3">
                <label
                  htmlFor="cp-elemen"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Elemen CP <span className="font-normal text-slate-400">(Opsional)</span>
                </label>
                <input
                  id="cp-elemen"
                  type="text"
                  value={elemen}
                  onChange={(e) => setElemen(e.target.value)}
                  placeholder="Misal: Aljabar"
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>
            </div>

            <div>
              <label
                htmlFor="cp-text-input"
                className="mb-1.5 block text-sm font-medium text-slate-800"
              >
                Teks Capaian Pembelajaran (CP) <span className="text-red-600">*</span>
              </label>
              <textarea
                id="cp-text-input"
                rows={4}
                required
                value={cpText}
                onChange={(e) => setCpText(e.target.value)}
                placeholder="Masukkan bunyi Capaian Pembelajaran Fase D untuk kelas dan semester ini..."
                className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
              />
            </div>

            {/* Daftar Bab (support single entry or multi-line paste) */}
            <div className="border-t border-slate-100 pt-4">
              <label
                htmlFor="cp-chapters-input"
                className="mb-1 block text-sm font-medium text-slate-800"
              >
                Daftar Bab Pembelajaran <span className="text-red-600">*</span>
              </label>
              <p className="mb-2.5 text-xs text-slate-500">
                Ketik satu judul Bab lalu klik &ldquo;+ Tambah Bab&rdquo;, atau tempel beberapa baris sekaligus dipisah tombol Enter.
              </p>

              <div className="flex flex-col gap-2 sm:flex-row sm:items-start">
                <textarea
                  id="cp-chapters-input"
                  rows={2}
                  value={chapterInput}
                  onChange={(e) => setChapterInput(e.target.value)}
                  placeholder={'Contoh:\nBab 1: Pola Bilangan\nBab 2: Koordinat Kartesius'}
                  className="block w-full flex-1 rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
                <button
                  type="button"
                  onClick={handleAddChapters}
                  className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-xl border border-indigo-200 bg-indigo-50 px-4 py-2.5 text-sm font-semibold text-indigo-900 transition-colors hover:bg-indigo-100 whitespace-nowrap"
                >
                  <Plus className="h-4 w-4" aria-hidden="true" />
                  <span>Tambah Bab</span>
                </button>
              </div>

              {chapters.length > 0 ? (
                <ol
                  data-testid="modal-chapters-list"
                  className="mt-3 divide-y divide-slate-100 rounded-xl border border-slate-200 bg-slate-50/70"
                >
                  {chapters.map((chapter, idx) => (
                    <li
                      key={`${chapter}-${idx}`}
                      className="flex items-center justify-between gap-3 px-3.5 py-2.5 text-sm text-slate-800"
                    >
                      <span className="min-w-0 flex-1 break-words">
                        <span className="mr-2 font-semibold tabular-nums text-indigo-800">
                          {idx + 1}.
                        </span>
                        {chapter}
                      </span>
                      <button
                        type="button"
                        onClick={() => handleRemoveChapter(idx)}
                        aria-label={`Hapus bab ${chapter}`}
                        className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-red-50 hover:text-red-600"
                      >
                        <Trash2 className="h-4 w-4" aria-hidden="true" />
                      </button>
                    </li>
                  ))}
                </ol>
              ) : (
                <p className="mt-3 text-xs text-slate-500">
                  Belum ada Bab ditambahkan.
                </p>
              )}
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
                <span>{isEditing ? 'Simpan Perubahan CP' : 'Simpan CP & Bab'}</span>
              )}
            </button>
          </div>
        </form>
      </div>
    </div>,
    document.body,
  );
}
