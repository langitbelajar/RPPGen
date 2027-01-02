import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ClipboardCheck,
  Clock,
  FileSpreadsheet,
  FileText,
  KeyRound,
  Layers,
  Loader2,
  Lock,
  Printer,
  ShieldCheck,
  Table2,
} from 'lucide-react';
import type {
  AppSettings,
  AssessmentQuestionItem,
  AssessmentType,
  CurriculumEdition,
  CurriculumMasterItem,
  FullAssessmentPackage,
  IdentitasTerkunci,
  KisiKisiItem,
  QuotaInfo,
  SchoolProfile,
  SemesterType,
} from '../types';
import {
  SessionExpiredError,
  generateAssessmentBlueprint,
  generateAssessmentQuestions,
} from '../services/api';
import {
  ASSESSMENT_PRESETS,
  ASSESSMENT_TYPE_OPTIONS,
  calculateAssessmentProportion,
  chunkArray,
  cleanItem,
  computeAssessmentRekap,
  filterCurriculumByEdition,
  findChapterRef,
  flattenChaptersForGrade,
  formatNipDisplay,
  formatSignaturePlaceAndDate,
  formatTodayIndonesian,
  getUniqueCurriculumSubjects,
  isEssayFormat,
  mergeAssessmentQuestions,
  normalizeCognitiveLevel,
  normalizeIdentitas,
  normalizeQuota,
  stripLatexDollar,
} from '../utils/helpers';
import {
  downloadAssessmentExcel,
  downloadExamPaperOnlyDocx,
  downloadFullAssessmentDocx,
} from '../utils/AssessmentExportBuilder';
import { extractRelevantCpForChapter } from '../utils/cpClauseFilter';
import { CpPreviewBox } from './CpPreviewBox';
import { CurriculumEditionToggle } from './CurriculumEditionToggle';
import { DocThemeColorPicker, useDocThemeColor } from './DocThemeColorPicker';

interface AssessmentBuilderTabProps {
  mode: 'teacher' | 'admin';
  sessionToken: string;
  appSettings: AppSettings;
  curriculum: CurriculumMasterItem[];
  curriculumEdition: CurriculumEdition;
  isSwitchingEdition?: boolean;
  onChangeCurriculumEdition: (edition: CurriculumEdition) => void;
  identitasTerkunci?: IdentitasTerkunci;
  schoolProfile?: SchoolProfile;
  quota?: QuotaInfo;
  onQuotaUpdated?: (quota: QuotaInfo) => void;
  onForceLogout: (reason: string) => void;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

type PreviewSubTab = 'kisi' | 'paper' | 'key';

const DEFAULT_PETUNJUK_UMUM: readonly string[] = [
  'Berdoalah terlebih dahulu sebelum mulai mengerjakan soal asesmen.',
  'Tuliskan nama lengkap, kelas, dan nomor absen Anda pada kolom identitas yang tersedia.',
  'Bacalah setiap wacana, tabel, atau stimulus kontekstual secara saksama sebelum menjawab pertanyaan.',
  'Untuk soal Pilihan Ganda, pilihlah satu jawaban yang paling tepat (A, B, C, atau D).',
  'Untuk soal Uraian, tuliskan langkah analisis dan jawaban secara runtut, jelas, dan lengkap.',
  'Periksa kembali seluruh jawaban Anda sebelum dikumpulkan kepada guru.',
];

function safeStr(value: unknown, fallback = '-'): string {
  const cleaned = stripLatexDollar(value, '').trim();
  return cleaned.length > 0 ? cleaned : fallback;
}

function getLevelBadgeClass(level: string): string {
  const norm = normalizeCognitiveLevel(level);
  if (norm === 'HOTS') {
    return 'border-rose-200 bg-rose-50 text-rose-800';
  }
  if (norm === 'MOTS') {
    return 'border-amber-200 bg-amber-50 text-amber-900';
  }
  return 'border-emerald-200 bg-emerald-50 text-emerald-800';
}

function SignatureBlock({
  identitas,
  tanggal,
  testId,
}: {
  identitas: IdentitasTerkunci;
  tanggal: string;
  testId: string;
}) {
  if (identitas.is_anonymous) return null;

  return (
    <div
      data-testid={testId}
      className="mt-8 grid grid-cols-2 gap-8 border-t border-slate-200 pt-6 text-xs text-slate-800 sm:text-sm"
    >
      <div>
        <p>Mengetahui,</p>
        <p className="font-medium">Kepala Sekolah,</p>
        <div className="h-16" aria-hidden="true" />
        <p className="font-bold underline">{safeStr(identitas.principal_name)}</p>
        <p className="text-xs tabular-nums text-slate-600">
          {formatNipDisplay(identitas.principal_nip_type, identitas.principal_nip)}
        </p>
      </div>
      <div>
        <p>{tanggal || '..........................., ...................'}</p>
        <p className="font-medium">Guru Mata Pelajaran,</p>
        <div className="h-16" aria-hidden="true" />
        <p className="font-bold underline">{safeStr(identitas.full_name)}</p>
        <p className="text-xs tabular-nums text-slate-600">
          {formatNipDisplay(identitas.nip_type, identitas.nip)}
        </p>
      </div>
    </div>
  );
}

export const AssessmentBuilderTab: React.FC<AssessmentBuilderTabProps> = ({
  mode,
  sessionToken,
  appSettings,
  curriculum,
  curriculumEdition,
  isSwitchingEdition = false,
  onChangeCurriculumEdition,
  identitasTerkunci,
  schoolProfile,
  quota,
  onQuotaUpdated,
  onForceLogout,
  onNotify,
}) => {
  const isAdminMode = mode === 'admin';
  const baseAssessmentDateRef = useRef<string>('');

  // ---- Subject & Semester state (Admin free-pick vs Teacher locked) ----
  const uniqueSubjects = useMemo(
    () => getUniqueCurriculumSubjects(curriculum),
    [curriculum],
  );
  const [adminSubject, setAdminSubject] = useState<string>(
    () => uniqueSubjects[0] ?? 'Matematika',
  );
  const [adminSemester, setAdminSemester] = useState<SemesterType>(
    appSettings.active_semester,
  );

  useEffect(() => {
    if (
      isAdminMode &&
      uniqueSubjects.length > 0 &&
      !uniqueSubjects.includes(adminSubject)
    ) {
      setAdminSubject(uniqueSubjects[0]);
    }
  }, [isAdminMode, uniqueSubjects, adminSubject]);

  useEffect(() => {
    if (isAdminMode) {
      setAdminSemester(appSettings.active_semester);
    }
  }, [isAdminMode, appSettings.active_semester]);

  const activeSubject = isAdminMode
    ? adminSubject
    : identitasTerkunci?.subject_area ?? '';
  const activeSemester: SemesterType = isAdminMode
    ? adminSemester
    : appSettings.active_semester;

  // ---- Grade & Chapter state ----
  const [gradeLevel, setGradeLevel] = useState<7 | 8 | 9>(8);

  const filteredCurriculum = useMemo(() => {
    if (!isAdminMode) return curriculum;
    return filterCurriculumByEdition(curriculum, curriculumEdition, adminSubject);
  }, [curriculum, isAdminMode, curriculumEdition, adminSubject]);

  const chapterOptions = useMemo(
    () => flattenChaptersForGrade(filteredCurriculum, gradeLevel, activeSemester),
    [filteredCurriculum, gradeLevel, activeSemester],
  );

  const [selectedChapterKey, setSelectedChapterKey] = useState<string>('');
  const [effectiveCpSelection, setEffectiveCpSelection] = useState<{
    key: string;
    text: string;
  } | null>(null);

  useEffect(() => {
    if (chapterOptions.length === 0) {
      setSelectedChapterKey('');
      return;
    }
    const stillExists = chapterOptions.some((c) => c.key === selectedChapterKey);
    if (!stillExists) {
      setSelectedChapterKey(chapterOptions[0].key);
    }
  }, [chapterOptions, selectedChapterKey]);

  const selectedChapter = useMemo(
    () => chapterOptions.find((c) => c.key === selectedChapterKey) ?? null,
    [chapterOptions, selectedChapterKey],
  );

  // ---- Teacher TP reference from CP-TP-ATP (schoolProfile.annual_plan_refs) ----
  const matchedAnnualRef = useMemo(() => {
    if (isAdminMode || !selectedChapter) return null;
    return findChapterRef(gradeLevel, selectedChapter.chapterTitle, schoolProfile);
  }, [isAdminMode, schoolProfile, gradeLevel, selectedChapter]);

  const matchedTpList = useMemo(
    () =>
      Array.isArray(matchedAnnualRef?.tp_list)
        ? matchedAnnualRef.tp_list.filter((t) => typeof t === 'string' && t.trim().length > 0)
        : [],
    [matchedAnnualRef],
  );

  const [useAnnualTpRef, setUseAnnualTpRef] = useState<boolean>(true);

  useEffect(() => {
    setUseAnnualTpRef(matchedTpList.length > 0);
  }, [matchedTpList.length, selectedChapterKey]);

  // ---- Assessment Configuration ----
  const [assessmentType, setAssessmentType] = useState<AssessmentType>(
    ASSESSMENT_TYPE_OPTIONS[0],
  );
  const [pgCount, setPgCount] = useState<number>(15);
  const [essayCount, setEssayCount] = useState<number>(5);
  const [durationMinutes, setDurationMinutes] = useState<number>(80);
  const [extraNote, setExtraNote] = useState<string>('');

  const proportion = useMemo(
    () => calculateAssessmentProportion(pgCount, essayCount),
    [pgCount, essayCount],
  );

  const isTotalValid = proportion.total >= 1 && proportion.total <= 30;

  // ---- Generation & Export State ----
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [progressStage, setProgressStage] = useState<string>('');
  const [progressPct, setProgressPct] = useState<number>(0);
  const [formError, setFormError] = useState<string>('');
  const [assessmentResult, setAssessmentResult] =
    useState<FullAssessmentPackage | null>(null);
  const [previewTab, setPreviewTab] = useState<PreviewSubTab>('kisi');
  const [downloadingKey, setDownloadingKey] = useState<string | null>(null);

  function applyPreset(pg: number, essay: number, duration: number) {
    setPgCount(pg);
    setEssayCount(essay);
    setDurationMinutes(duration);
  }

  async function handleGenerateAssessment(e: React.FormEvent<HTMLFormElement>) {
    e.preventDefault();
    setFormError('');

    if (isAdminMode && !activeSubject) {
      setFormError('Pilih mata pelajaran dari Master CP terlebih dahulu.');
      return;
    }

    if (!selectedChapter) {
      setFormError(
        `Belum ada daftar Bab untuk ${activeSubject || 'mata pelajaran ini'} Kelas ${gradeLevel} Semester ${activeSemester}.`,
      );
      return;
    }

    if (!isTotalValid) {
      setFormError(
        'Total soal harus antara 1 sampai 30 butir (Pilihan Ganda 0–25 dan Uraian 0–10).',
      );
      return;
    }

    if (!isAdminMode && quota && quota.remaining < 1) {
      setFormError(
        'Sisa kuota bulan ini tidak mencukupi (dibutuhkan 1 kuota untuk membuat paket asesmen). Hubungi Admin jika perlu penambahan kuota.',
      );
      return;
    }

    const safeDuration = Math.max(15, Math.min(240, Math.round(durationMinutes || 80)));

    let combinedExtraNote = extraNote.trim();
    if (!isAdminMode && useAnnualTpRef && matchedTpList.length > 0) {
      const tpBlock = `Gunakan daftar Tujuan Pembelajaran (TP) resmi dari CP-TP-ATP Bab ini sebagai acuan utama kisi-kisi:\n${matchedTpList
        .map((tp, idx) => `${idx + 1}. ${tp}`)
        .join('\n')}`;
      combinedExtraNote = combinedExtraNote
        ? `${combinedExtraNote}\n\n${tpBlock}`
        : tpBlock;
    }

    setIsGenerating(true);
    setProgressPct(12);
    setProgressStage('Tahap 1/2: Menyusun Kisi-Kisi Asesmen Berbasis Analisis...');

    try {
      // TAHAP 1: Menyusun Kisi-Kisi Asesmen
      const submittedCpText =
        (effectiveCpSelection?.key === selectedChapter.key &&
          effectiveCpSelection.text.trim()) ||
        extractRelevantCpForChapter(
          selectedChapter.cpText,
          selectedChapter.chapterTitle,
        ).formattedFocusedCp ||
        selectedChapter.cpText;

      const blueprintRes = await generateAssessmentBlueprint(sessionToken, {
        anonymous_mode: isAdminMode,
        ...(isAdminMode
          ? { subject_area: activeSubject, semester: activeSemester }
          : {}),
        grade_level: gradeLevel,
        chapter_title: selectedChapter.chapterTitle,
        cp_text: submittedCpText,
        assessment_type: assessmentType,
        pg_count: proportion.pgCount,
        essay_count: proportion.essayCount,
        duration_minutes: safeDuration,
        extra_note: combinedExtraNote,
        curriculum_edition: curriculumEdition,
      });

      const kisiKisi: KisiKisiItem[] = Array.isArray(blueprintRes.kisi_kisi)
        ? blueprintRes.kisi_kisi
        : [];

      if (kisiKisi.length === 0) {
        throw new Error(
          'Server tidak mengembalikan butir kisi-kisi asesmen. Silakan coba kembali.',
        );
      }

      const batches = chunkArray(kisiKisi, 10);
      const accumulatedItems: AssessmentQuestionItem[] = [];
      const accumulatedWarnings: string[] = Array.isArray(blueprintRes.audit_warnings)
        ? [...blueprintRes.audit_warnings]
        : [];

      // TAHAP 2: Mengembangkan Naskah Soal per Batch (maks 10 butir/request)
      for (let b = 0; b < batches.length; b++) {
        const batch = batches[b];
        const firstNo = batch[0]?.nomor_soal ?? b * 10 + 1;
        const lastNo = batch[batch.length - 1]?.nomor_soal ?? firstNo + batch.length - 1;
        const isFinalBatch = b === batches.length - 1;

        setProgressPct(Math.min(92, 25 + Math.round(((b + 0.35) / batches.length) * 65)));
        setProgressStage(
          `Tahap 2/2: Menyusun Naskah Soal Analisis (Butir ${firstNo}–${lastNo} dari ${kisiKisi.length})...`,
        );

        const qRes = await generateAssessmentQuestions(sessionToken, {
          anonymous_mode: isAdminMode,
          ...(isAdminMode
            ? { subject_area: activeSubject, semester: activeSemester }
            : {}),
          grade_level: gradeLevel,
          chapter_title: selectedChapter.chapterTitle,
          assessment_type: assessmentType,
          kisi_kisi_batch: batch,
          is_final_batch: isFinalBatch,
          total_soal_paket: kisiKisi.length,
          extra_note: combinedExtraNote,
        });

        if (Array.isArray(qRes.items)) {
          accumulatedItems.push(...qRes.items);
        }
        if (Array.isArray(qRes.audit_warnings)) {
          accumulatedWarnings.push(...qRes.audit_warnings);
        }

        if (isFinalBatch && !isAdminMode && qRes.quota && onQuotaUpdated) {
          onQuotaUpdated(normalizeQuota(qRes.quota));
        }
      }

      const mergedItems = mergeAssessmentQuestions(kisiKisi, accumulatedItems);
      const uniqueWarnings = Array.from(
        new Set(accumulatedWarnings.map((w) => String(w || '').trim()).filter(Boolean)),
      );

      const resolvedIdentity: IdentitasTerkunci = isAdminMode
        ? {
            full_name: '',
            nip_type: 'NIP',
            nip: '',
            subject_area: activeSubject,
            school_name: '',
            principal_name: '',
            principal_nip_type: 'NIP',
            principal_nip: '',
            is_anonymous: true,
          }
        : normalizeIdentitas(blueprintRes.identitas_terkunci ?? identitasTerkunci);

      const rawAssessmentDate =
        blueprintRes.metadata_asesmen?.tanggal_dibuat || formatTodayIndonesian();
      baseAssessmentDateRef.current = rawAssessmentDate;
      const resolvedAssessmentDate = isAdminMode
        ? rawAssessmentDate
        : formatSignaturePlaceAndDate(schoolProfile, rawAssessmentDate);

      const fullPkg: FullAssessmentPackage = {
        identitas_terkunci: resolvedIdentity,
        app_settings: {
          active_semester: activeSemester,
          academic_year:
            blueprintRes.app_settings?.academic_year || appSettings.academic_year,
        },
        metadata_asesmen: {
          ...blueprintRes.metadata_asesmen,
          grade_level: blueprintRes.metadata_asesmen?.grade_level || gradeLevel,
          kelas: blueprintRes.metadata_asesmen?.kelas || `Kelas ${gradeLevel}`,
          fase: blueprintRes.metadata_asesmen?.fase || 'D',
          subject_area: activeSubject || resolvedIdentity.subject_area,
          semester: blueprintRes.metadata_asesmen?.semester || activeSemester,
          tahun_ajaran:
            blueprintRes.metadata_asesmen?.tahun_ajaran || appSettings.academic_year,
          chapter_title:
            blueprintRes.metadata_asesmen?.chapter_title ||
            blueprintRes.metadata_asesmen?.bab ||
            selectedChapter.chapterTitle,
          bab:
            blueprintRes.metadata_asesmen?.bab ||
            blueprintRes.metadata_asesmen?.chapter_title ||
            selectedChapter.chapterTitle,
          cp_text: blueprintRes.metadata_asesmen?.cp_text || submittedCpText,
          assessment_type:
            blueprintRes.metadata_asesmen?.assessment_type || assessmentType,
          duration_minutes:
            blueprintRes.metadata_asesmen?.duration_minutes || safeDuration,
          alokasi_waktu:
            blueprintRes.metadata_asesmen?.alokasi_waktu || `${safeDuration} menit`,
          tanggal_dibuat: resolvedAssessmentDate,
        },
        rekap_proporsi: computeAssessmentRekap(
          kisiKisi,
          mergedItems,
          blueprintRes.rekap_proporsi,
        ),
        kisi_kisi: kisiKisi,
        items: mergedItems,
        audit_warnings: uniqueWarnings,
      };

      setProgressPct(100);
      setProgressStage('Menyiapkan pratinjau & mengunduh Paket Lengkap Word (.docx)...');
      setAssessmentResult(fullPkg);
      setPreviewTab('kisi');

      // Unduh otomatis Word Paket Lengkap (.docx)
      try {
        const filename = await downloadFullAssessmentDocx(fullPkg);
        onNotify(
          'success',
          `Paket Asesmen (${mergedItems.length} soal) selesai disusun! File ${filename} otomatis diunduh.`,
        );
      } catch {
        onNotify(
          'info',
          'Paket Asesmen selesai disusun. Klik tombol Unduh Paket Lengkap Word (.docx) di bawah.',
        );
      }
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      setFormError(
        err instanceof Error
          ? err.message
          : 'Gagal menyusun paket asesmen dan kisi-kisi. Silakan coba kembali.',
      );
    } finally {
      setIsGenerating(false);
      setProgressStage('');
      setProgressPct(0);
    }
  }

  const effectiveAssessmentResult = useMemo<FullAssessmentPackage | null>(() => {
    if (!assessmentResult) return null;
    if (isAdminMode || assessmentResult.identitas_terkunci?.is_anonymous) {
      return assessmentResult;
    }
    const liveSignatureDate = formatSignaturePlaceAndDate(
      schoolProfile,
      baseAssessmentDateRef.current || assessmentResult.metadata_asesmen.tanggal_dibuat,
    );
    return {
      ...assessmentResult,
      metadata_asesmen: {
        ...assessmentResult.metadata_asesmen,
        tanggal_dibuat: liveSignatureDate,
      },
    };
  }, [assessmentResult, isAdminMode, schoolProfile]);

  const { themeColor, palette, setThemeColor } = useDocThemeColor();

  async function handleDownloadFullWord() {
    if (!effectiveAssessmentResult) return;
    setDownloadingKey('full-word');
    try {
      const filename = await downloadFullAssessmentDocx(
        effectiveAssessmentResult,
        themeColor,
      );
      onNotify('success', `Paket Lengkap Word (${filename}) berhasil diunduh.`);
    } catch {
      onNotify('error', 'Gagal membuat file Word Paket Lengkap.');
    } finally {
      setDownloadingKey(null);
    }
  }

  async function handleDownloadExamOnly() {
    if (!effectiveAssessmentResult) return;
    setDownloadingKey('paper-only');
    try {
      const filename = await downloadExamPaperOnlyDocx(
        effectiveAssessmentResult,
        themeColor,
      );
      onNotify('success', `Naskah Soal Saja (${filename}) berhasil diunduh.`);
    } catch {
      onNotify('error', 'Gagal membuat file Word Naskah Soal.');
    } finally {
      setDownloadingKey(null);
    }
  }

  function handleDownloadExcel() {
    if (!effectiveAssessmentResult) return;
    setDownloadingKey('excel');
    try {
      const filename = downloadAssessmentExcel(effectiveAssessmentResult);
      onNotify('success', `Kisi-Kisi Excel (${filename}) berhasil diunduh.`);
    } catch {
      onNotify('error', 'Gagal membuat file Excel Kisi-Kisi.');
    } finally {
      setDownloadingKey(null);
    }
  }

  // ---- Derived Preview Collections ----
  const previewIsAnonymous = Boolean(effectiveAssessmentResult?.identitas_terkunci?.is_anonymous);
  const pgQuestions = useMemo(
    () =>
      (assessmentResult?.items ?? []).filter((it) => !isEssayFormat(it.bentuk_soal)),
    [assessmentResult],
  );
  const essayQuestions = useMemo(
    () =>
      (assessmentResult?.items ?? []).filter((it) => isEssayFormat(it.bentuk_soal)),
    [assessmentResult],
  );
  const petunjukList = useMemo(() => {
    const raw = assessmentResult?.metadata_asesmen?.petunjuk_umum;
    if (Array.isArray(raw) && raw.length > 0) {
      return raw.map((p) => cleanItem(p)).filter(Boolean);
    }
    return [...DEFAULT_PETUNJUK_UMUM];
  }, [assessmentResult]);

  return (
    <div data-testid={`assessment-builder-${mode}`} className="space-y-6 animate-fade-in">
      {/* ================================================================= */}
      {/* FORMULIR INPUT PAKET ASESMEN PER BAB                              */}
      {/* ================================================================= */}
      <form
        onSubmit={handleGenerateAssessment}
        className="glass-panel no-print rounded-3xl p-5 sm:p-7"
        noValidate
      >
        <div className="mb-6 border-b border-slate-200/80 pb-4">
          <h2 className="text-lg font-bold tracking-tight text-slate-900 sm:text-xl">
            {isAdminMode
              ? 'Buat Paket Asesmen & Kisi-Kisi Bab (Mode Tanpa Identitas)'
              : 'Paket Asesmen & Kisi-Kisi per Bab (30% LOTS · 40% MOTS · 30% HOTS)'}
          </h2>
          <p className="mt-1 text-xs text-slate-600 sm:text-sm">
            Susun kisi-kisi resmi, naskah soal berbasis analisis/stimulus siap fotokopi untuk murid,
            serta kunci jawaban dan pedoman penskoran lengkap dalam format Word (.docx) dan Excel (.xlsx).
          </p>
        </div>

        {formError && (
          <div
            role="alert"
            data-testid="assessment-form-error"
            className="mb-5 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50/95 px-4 py-3 text-sm text-red-800"
          >
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-600" aria-hidden="true" />
            <span>{formError}</span>
          </div>
        )}

        <div className="space-y-6">
          {/* Switcher Cepat Edisi Kurikulum */}
          <CurriculumEditionToggle
            value={curriculumEdition}
            onChange={onChangeCurriculumEdition}
            isLoading={isSwitchingEdition}
            disabled={isGenerating}
            label={isAdminMode ? 'Edisi Urutan Bab' : 'Edisi Kurikulum & Urutan Bab'}
            helperText="Mengubah edisi langsung menyesuaikan daftar Bab dan CP Fokus Bab yang dijadikan dasar kisi-kisi."
            testId={
              isAdminMode
                ? 'admin-assessment-edition-toggle'
                : 'teacher-assessment-edition-toggle'
            }
          />

          {/* 1. IDENTITAS / PEMILIHAN MAPEL */}
          {isAdminMode ? (
            <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label
                  htmlFor="assessment-admin-subject"
                  className="mb-1.5 block text-sm font-semibold text-slate-800"
                >
                  1. Pilih Mata Pelajaran (Master CP)
                </label>
                <select
                  id="assessment-admin-subject"
                  data-testid="assessment-admin-subject"
                  value={adminSubject}
                  onChange={(e) => setAdminSubject(e.target.value)}
                  disabled={isGenerating || uniqueSubjects.length === 0}
                  className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                >
                  {uniqueSubjects.length === 0 ? (
                    <option value="">Belum ada data Master CP</option>
                  ) : (
                    uniqueSubjects.map((subj) => (
                      <option key={subj} value={subj}>
                        {subj}
                      </option>
                    ))
                  )}
                </select>
              </div>

              <div>
                <span className="mb-1.5 block text-sm font-semibold text-slate-800">
                  Semester
                </span>
                <div
                  role="radiogroup"
                  aria-label="Pilih semester asesmen"
                  className="grid grid-cols-2 gap-2"
                >
                  {(['Ganjil', 'Genap'] as const).map((sem) => {
                    const active = adminSemester === sem;
                    return (
                      <button
                        key={sem}
                        type="button"
                        role="radio"
                        aria-checked={active}
                        data-testid={`assessment-admin-semester-${sem.toLowerCase()}`}
                        disabled={isGenerating}
                        onClick={() => setAdminSemester(sem)}
                        className={`rounded-xl border px-4 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap ${
                          active
                            ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                            : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:bg-indigo-50/40'
                        }`}
                      >
                        Semester {sem}
                      </button>
                    );
                  })}
                </div>
              </div>
            </div>
          ) : (
            <div
              data-testid="assessment-teacher-identity-summary"
              className="rounded-2xl border border-slate-200/90 bg-slate-50/80 px-4 py-3.5"
            >
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600 sm:text-sm">
                <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
                  <Lock className="h-4 w-4 text-indigo-700" aria-hidden="true" />
                  <span className="font-semibold text-slate-900">
                    {identitasTerkunci?.subject_area || '-'}
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>{identitasTerkunci?.school_name || '-'}</span>
                </div>
                <span className="font-semibold tabular-nums text-indigo-900">
                  Tahun Ajaran {appSettings.academic_year} · Semester {appSettings.active_semester}
                </span>
              </div>
            </div>
          )}

          {/* 2. PILIH KELAS & BAB PEMBELAJARAN */}
          <div className="space-y-4">
            <div>
              <span className="mb-1.5 block text-sm font-semibold text-slate-800">
                {isAdminMode ? '2. Pilih Kelas (Fase D)' : '1. Pilih Kelas (Fase D)'}
              </span>
              <div
                role="radiogroup"
                aria-label="Pilih kelas SMP Fase D"
                className="grid grid-cols-3 gap-2.5 sm:max-w-md"
              >
                {([7, 8, 9] as const).map((g) => {
                  const active = gradeLevel === g;
                  return (
                    <button
                      key={g}
                      type="button"
                      role="radio"
                      aria-checked={active}
                      data-testid={`assessment-grade-${g}`}
                      disabled={isGenerating}
                      onClick={() => setGradeLevel(g)}
                      className={`rounded-xl border px-4 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap ${
                        active
                          ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                          : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:bg-indigo-50/40'
                      }`}
                    >
                      Kelas {g}
                    </button>
                  );
                })}
              </div>
            </div>

            <div>
              <label
                htmlFor={`assessment-chapter-${mode}`}
                className="mb-1.5 block text-sm font-semibold text-slate-800"
              >
                {isAdminMode ? '3. Pilih Bab Pembelajaran' : '2. Pilih Bab Pembelajaran'}
              </label>

              {chapterOptions.length === 0 ? (
                <div
                  data-testid="assessment-empty-chapters"
                  className="rounded-xl border border-amber-200 bg-amber-50/90 px-4 py-3 text-xs text-amber-900 sm:text-sm"
                >
                  Belum ada Bab pada Master CP untuk{' '}
                  <strong>{activeSubject || 'mapel ini'}</strong> Kelas {gradeLevel} Semester{' '}
                  {activeSemester}. Coba ganti kelas{isAdminMode ? ' atau semester' : ''}.
                </div>
              ) : (
                <>
                  <select
                    id={`assessment-chapter-${mode}`}
                    data-testid="assessment-chapter-select"
                    value={selectedChapterKey}
                    onChange={(e) => setSelectedChapterKey(e.target.value)}
                    disabled={isGenerating}
                    className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  >
                    {chapterOptions.map((opt) => (
                      <option key={opt.key} value={opt.key}>
                        {opt.chapterTitle}
                      </option>
                    ))}
                  </select>

                  {selectedChapter && (
                    <CpPreviewBox
                      cpText={selectedChapter.cpText}
                      chapterTitle={selectedChapter.chapterTitle}
                      elemen={selectedChapter.elemen}
                      testId="assessment-cp-box"
                      className="mt-3"
                      onSelectedCpChange={(cp) =>
                        setEffectiveCpSelection({
                          key: selectedChapter.key,
                          text: cp,
                        })
                      }
                    />
                  )}

                  {/* Rujukan TP dari CP-TP-ATP (Khusus Mode Guru) */}
                  {!isAdminMode && matchedTpList.length > 0 && (
                    <div
                      data-testid="assessment-tp-ref-box"
                      className="mt-3 rounded-xl border border-emerald-200 bg-emerald-50/75 p-3.5"
                    >
                      <label className="flex cursor-pointer items-start gap-2.5">
                        <input
                          type="checkbox"
                          data-testid="assessment-use-tp-checkbox"
                          checked={useAnnualTpRef}
                          onChange={(e) => setUseAnnualTpRef(e.target.checked)}
                          disabled={isGenerating}
                          className="mt-0.5 h-4 w-4 rounded border-emerald-400 text-emerald-700 focus:ring-emerald-600"
                        />
                        <div className="min-w-0 text-xs text-emerald-950">
                          <span className="font-semibold">
                            Gunakan daftar TP dari CP–TP–ATP Bab ini sebagai acuan Kisi-Kisi (
                            {matchedTpList.length} TP tersedia)
                          </span>
                          <ul className="mt-1.5 list-disc space-y-0.5 pl-4 text-emerald-900/90">
                            {matchedTpList.slice(0, 3).map((tp, idx) => (
                              <li key={idx}>{tp}</li>
                            ))}
                            {matchedTpList.length > 3 && (
                              <li className="italic">
                                +{matchedTpList.length - 3} TP lainnya akan disertakan otomatis
                              </li>
                            )}
                          </ul>
                        </div>
                      </label>
                    </div>
                  )}
                </>
              )}
            </div>
          </div>

          {/* 3. PENGATURAN PAKET SOAL & PROPORSI 30/40/30 */}
          <div className="space-y-4 rounded-2xl border border-slate-200/90 bg-white/80 p-4 sm:p-5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="flex items-center gap-2 text-sm font-bold text-slate-900">
                <ClipboardCheck className="h-4 w-4 text-indigo-800" aria-hidden="true" />
                <span>
                  {isAdminMode ? '4.' : '3.'} Pengaturan Paket Soal &amp; Proporsi Kognitif
                </span>
              </h3>
              <span className="text-xs font-medium text-slate-500">
                Target Proporsi: 30% LOTS · 40% MOTS · 30% HOTS
              </span>
            </div>

            {/* Jenis Asesmen */}
            <div>
              <label
                htmlFor={`assessment-type-${mode}`}
                className="mb-1.5 block text-xs font-semibold text-slate-700 sm:text-sm"
              >
                Jenis Asesmen
              </label>
              <select
                id={`assessment-type-${mode}`}
                data-testid="assessment-type-select"
                value={assessmentType}
                onChange={(e) => setAssessmentType(e.target.value as AssessmentType)}
                disabled={isGenerating}
                className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
              >
                {ASSESSMENT_TYPE_OPTIONS.map((opt) => (
                  <option key={opt} value={opt}>
                    {opt}
                  </option>
                ))}
              </select>
            </div>

            {/* Preset Komposisi Cepat */}
            <div>
              <span className="mb-2 block text-xs font-semibold text-slate-700">
                Preset Komposisi Cepat (Otomatis 30% LOTS · 40% MOTS · 30% HOTS)
              </span>
              <div className="flex flex-wrap gap-2">
                {ASSESSMENT_PRESETS.map((preset) => {
                  const isActive =
                    pgCount === preset.pgCount && essayCount === preset.essayCount;
                  return (
                    <button
                      key={preset.id}
                      type="button"
                      data-testid={`assessment-preset-${preset.id}`}
                      disabled={isGenerating}
                      onClick={() =>
                        applyPreset(preset.pgCount, preset.essayCount, preset.durationMinutes)
                      }
                      className={`rounded-xl border px-3.5 py-2 text-xs font-semibold transition-colors whitespace-nowrap ${
                        isActive
                          ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                          : 'border-slate-300 bg-white text-slate-700 hover:border-indigo-300 hover:bg-indigo-50/60'
                      }`}
                    >
                      {preset.label}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Input Manual Jumlah PG, Uraian, Durasi */}
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
              <div>
                <label
                  htmlFor={`assessment-pg-${mode}`}
                  className="mb-1.5 block text-xs font-semibold text-slate-700"
                >
                  Jumlah Pilihan Ganda (0–25)
                </label>
                <input
                  id={`assessment-pg-${mode}`}
                  data-testid="assessment-pg-input"
                  type="number"
                  min={0}
                  max={25}
                  value={pgCount}
                  disabled={isGenerating}
                  onChange={(e) => {
                    const n = parseInt(e.target.value, 10);
                    setPgCount(Number.isNaN(n) ? 0 : Math.max(0, Math.min(25, n)));
                  }}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor={`assessment-essay-${mode}`}
                  className="mb-1.5 block text-xs font-semibold text-slate-700"
                >
                  Jumlah Uraian (0–10)
                </label>
                <input
                  id={`assessment-essay-${mode}`}
                  data-testid="assessment-essay-input"
                  type="number"
                  min={0}
                  max={10}
                  value={essayCount}
                  disabled={isGenerating}
                  onChange={(e) => {
                    const n = parseInt(e.target.value, 10);
                    setEssayCount(Number.isNaN(n) ? 0 : Math.max(0, Math.min(10, n)));
                  }}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              <div>
                <label
                  htmlFor={`assessment-duration-${mode}`}
                  className="mb-1.5 flex items-center gap-1 text-xs font-semibold text-slate-700"
                >
                  <Clock className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
                  <span>Durasi Pengerjaan (menit)</span>
                </label>
                <input
                  id={`assessment-duration-${mode}`}
                  data-testid="assessment-duration-input"
                  type="number"
                  min={15}
                  max={240}
                  value={durationMinutes}
                  disabled={isGenerating}
                  onChange={(e) => {
                    const n = parseInt(e.target.value, 10);
                    setDurationMinutes(Number.isNaN(n) ? 80 : Math.max(15, Math.min(240, n)));
                  }}
                  className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>
            </div>

            {/* Kartu Kalkulasi Proporsi Real-Time */}
            <div
              data-testid="assessment-proportion-card"
              className="rounded-2xl border border-indigo-200/80 bg-indigo-50/50 p-4"
            >
              <div className="mb-3 flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="font-bold text-indigo-950">
                  Kalkulasi Proporsi Real-Time ({proportion.total} Butir Soal)
                </span>
                <span
                  className={`font-semibold tabular-nums ${
                    isTotalValid ? 'text-emerald-700' : 'text-red-700'
                  }`}
                >
                  {isTotalValid
                    ? `${proportion.pgCount} PG + ${proportion.essayCount} Uraian · Valid (1–30 soal)`
                    : 'Total soal harus antara 1 s.d. 30 butir'}
                </span>
              </div>

              <div className="grid grid-cols-1 gap-2.5 md:grid-cols-3">
                <div
                  data-testid="proportion-lots"
                  className="rounded-xl border border-emerald-200 bg-emerald-50/95 px-3.5 py-2.5 text-xs text-emerald-950"
                >
                  <p className="font-bold text-emerald-900">
                    LOTS (C1–C2 · Pemahaman Stimulus)
                  </p>
                  <p className="mt-1 text-sm font-bold tabular-nums text-emerald-800">
                    {proportion.lotsCount} soal (~{proportion.lotsPct}%)
                  </p>
                </div>

                <div
                  data-testid="proportion-mots"
                  className="rounded-xl border border-amber-200 bg-amber-50/95 px-3.5 py-2.5 text-xs text-amber-950"
                >
                  <p className="font-bold text-amber-900">MOTS (C3 · Aplikasi Kasus)</p>
                  <p className="mt-1 text-sm font-bold tabular-nums text-amber-800">
                    {proportion.motsCount} soal (~{proportion.motsPct}%)
                  </p>
                </div>

                <div
                  data-testid="proportion-hots"
                  className="rounded-xl border border-rose-200 bg-rose-50/95 px-3.5 py-2.5 text-xs text-rose-950"
                >
                  <p className="font-bold text-rose-900">
                    HOTS (C4–C6 · Penalaran &amp; Evaluasi)
                  </p>
                  <p className="mt-1 text-sm font-bold tabular-nums text-rose-800">
                    {proportion.hotsCount} soal (~{proportion.hotsPct}%)
                  </p>
                </div>
              </div>

              <p className="mt-3 text-xs italic leading-relaxed text-slate-600">
                Seluruh butir soal (LOTS, MOTS, dan HOTS) dikembangkan berbasis analisis/stimulus
                kontekstual, opsi PG A–D, tanpa redaksi negatif.
              </p>
            </div>

            {/* Catatan Tambahan */}
            <div>
              <label
                htmlFor={`assessment-note-${mode}`}
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                Catatan / Fokus Materi Tambahan (Opsional)
              </label>
              <input
                id={`assessment-note-${mode}`}
                data-testid="assessment-extra-note"
                type="text"
                value={extraNote}
                disabled={isGenerating}
                onChange={(e) => setExtraNote(e.target.value)}
                placeholder="Misal: Sertakan 2 stimulus tabel data dan tekankan penalaran kehidupan sehari-hari murid"
                className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
              />
            </div>
          </div>

          {/* PROGRESS BAR 2 TAHAP OTOMATIS */}
          {isGenerating && (
            <div
              data-testid="assessment-progress"
              className="rounded-2xl border border-indigo-200 bg-indigo-50/90 p-4"
            >
              <div className="flex items-center justify-between gap-3 text-xs font-semibold text-indigo-950 sm:text-sm">
                <span className="flex items-center gap-2">
                  <Loader2 className="h-4 w-4 animate-spin text-indigo-700" aria-hidden="true" />
                  <span>{progressStage || 'Memproses paket asesmen...'}</span>
                </span>
                <span className="tabular-nums text-indigo-800">{progressPct}%</span>
              </div>
              <div className="mt-2.5 h-2.5 w-full overflow-hidden rounded-full bg-indigo-200/80">
                <div
                  className="h-full rounded-full bg-indigo-800 transition-all duration-300"
                  style={{ width: `${Math.max(8, progressPct)}%` }}
                />
              </div>
            </div>
          )}

          {/* TOMBOL UTAMA */}
          <div className="flex flex-col gap-3 pt-1 sm:flex-row sm:items-center sm:justify-between">
            <p className="text-xs text-slate-600">
              {isAdminMode
                ? 'Mode Admin tanpa kuota: seluruh dokumen otomatis dicetak bersih tanpa identitas sekolah maupun penyusun.'
                : `Sisa kuota bulan ini: ${quota?.remaining ?? 0} dari ${quota?.limit ?? 0} kuota.`}
            </p>
            <button
              type="submit"
              data-testid="assessment-submit-btn"
              disabled={isGenerating || !selectedChapter || !isTotalValid}
              className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-3 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
            >
              {isGenerating ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                  <span>Menyusun Paket Asesmen...</span>
                </>
              ) : (
                <>
                  <Layers className="h-4 w-4" aria-hidden="true" />
                  <span>
                    {isAdminMode
                      ? 'Buat Kisi-Kisi & Naskah Soal (Tanpa Identitas)'
                      : 'Buat Kisi-Kisi & Naskah Soal Asesmen (1 Kuota)'}
                  </span>
                </>
              )}
            </button>
          </div>
        </div>
      </form>

      {/* ================================================================= */}
      {/* PRATINJAU HASIL (3 SUB-TAB + 4 TOMBOL EKSPOR)                     */}
      {/* ================================================================= */}
      {assessmentResult && (
        <section
          data-testid="assessment-preview-section"
          className="space-y-5 animate-fade-in"
        >
          {/* Banner Stateless + 4 Tombol Ekspor */}
          <div className="no-print rounded-3xl border border-emerald-200/90 bg-emerald-50/85 p-5 shadow-xs">
            <div className="flex items-start gap-3">
              <CheckCircle2
                className="mt-0.5 h-5 w-5 shrink-0 text-emerald-700"
                aria-hidden="true"
              />
              <div className="min-w-0 flex-1">
                <h3 className="text-sm font-bold text-emerald-950 sm:text-base">
                  Paket Asesmen Berbasis Analisis Selesai Disusun (
                  {assessmentResult.items.length} Butir Soal)
                </h3>
                <p className="mt-1 text-xs leading-relaxed text-emerald-900/90">
                  Dokumen bersifat <strong>stateless</strong> (tidak disimpan di server). Simpan file
                  Word atau Excel ke perangkat Anda sekarang.
                  {previewIsAnonymous &&
                    ' Seluruh dokumen dicetak bersih tanpa identitas sekolah, guru, maupun kepala sekolah.'}
                </p>

                <div className="mt-3">
                  <DocThemeColorPicker value={themeColor} onChange={setThemeColor} />
                </div>

                <div className="mt-3 flex flex-wrap items-center gap-2.5">
                  <button
                    type="button"
                    data-testid="btn-download-assessment-full-word"
                    disabled={downloadingKey !== null}
                    onClick={() => void handleDownloadFullWord()}
                    className="inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-4 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap sm:text-sm"
                  >
                    <FileText className="h-4 w-4" aria-hidden="true" />
                    <span>
                      {downloadingKey === 'full-word'
                        ? 'Menyiapkan Word...'
                        : 'Unduh Paket Lengkap Word (.docx)'}
                    </span>
                  </button>

                  <button
                    type="button"
                    data-testid="btn-download-assessment-paper-only"
                    disabled={downloadingKey !== null}
                    onClick={() => void handleDownloadExamOnly()}
                    className="inline-flex items-center gap-2 rounded-xl border border-indigo-300 bg-white px-4 py-2.5 text-xs font-semibold text-indigo-950 transition-colors hover:bg-indigo-50 disabled:opacity-60 whitespace-nowrap sm:text-sm"
                  >
                    <ClipboardCheck className="h-4 w-4 text-indigo-700" aria-hidden="true" />
                    <span>
                      {downloadingKey === 'paper-only'
                        ? 'Menyiapkan Naskah...'
                        : 'Unduh Naskah Soal Saja (.docx)'}
                    </span>
                  </button>

                  <button
                    type="button"
                    data-testid="btn-download-assessment-excel"
                    disabled={downloadingKey !== null}
                    onClick={handleDownloadExcel}
                    className="inline-flex items-center gap-2 rounded-xl bg-emerald-700 px-4 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-emerald-800 disabled:opacity-60 whitespace-nowrap sm:text-sm"
                  >
                    <FileSpreadsheet className="h-4 w-4" aria-hidden="true" />
                    <span>Unduh Kisi-Kisi Excel (.xlsx)</span>
                  </button>

                  <button
                    type="button"
                    data-testid="btn-print-assessment"
                    onClick={() => window.print()}
                    className="inline-flex items-center gap-2 rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-slate-800 transition-colors hover:bg-slate-50 whitespace-nowrap sm:text-sm"
                  >
                    <Printer className="h-4 w-4 text-slate-600" aria-hidden="true" />
                    <span>Cetak / Simpan PDF</span>
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* Audit Warnings */}
          {assessmentResult.audit_warnings.length > 0 && (
            <div
              data-testid="assessment-audit-warnings"
              className="no-print rounded-2xl border border-amber-300/90 bg-amber-50/95 p-4 text-xs text-amber-950 sm:text-sm"
            >
              <div className="mb-1.5 flex items-center gap-2 font-bold text-amber-900">
                <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600" aria-hidden="true" />
                <span>Catatan Pemeriksaan Kualitas Soal</span>
              </div>
              <ul className="list-disc space-y-1 pl-5 text-xs leading-relaxed text-amber-900">
                {assessmentResult.audit_warnings.map((w, idx) => (
                  <li key={idx}>{w}</li>
                ))}
              </ul>
            </div>
          )}

          {/* 3 Sub-Tab Pratinjau */}
          <div
            role="tablist"
            aria-label="Pratinjau paket asesmen"
            className="glass-panel-subtle no-print flex gap-1.5 overflow-x-auto rounded-2xl p-1.5"
          >
            {[
              { id: 'kisi' as const, label: 'Kisi-Kisi Asesmen', icon: Table2 },
              { id: 'paper' as const, label: 'Naskah Soal (Siap Cetak)', icon: FileText },
              {
                id: 'key' as const,
                label: 'Kunci Jawaban & Pedoman Penskoran',
                icon: KeyRound,
              },
            ].map((tab) => {
              const Icon = tab.icon;
              const active = previewTab === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  data-testid={`assessment-subtab-${tab.id}`}
                  aria-selected={active}
                  onClick={() => setPreviewTab(tab.id)}
                  className={`inline-flex shrink-0 items-center gap-2 rounded-xl px-4 py-2.5 text-xs font-semibold transition-all whitespace-nowrap sm:text-sm ${
                    active
                      ? 'bg-indigo-900 text-white shadow-xs'
                      : 'text-slate-600 hover:bg-white/75 hover:text-slate-900'
                  }`}
                >
                  <Icon className="h-4 w-4" aria-hidden="true" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </div>

          {/* =============================================================== */}
          {/* SUB-TAB 1: KISI-KISI ASESMEN                                    */}
          {/* =============================================================== */}
          {previewTab === 'kisi' && (
            <div
              data-testid="assessment-preview-kisi"
              data-doc-theme={themeColor}
              className="print-document-sheet rounded-3xl border border-slate-200 bg-white p-5 shadow-sm sm:p-7"
            >
              <div
                className="border-b-2 pb-4 text-center"
                style={{ borderBottomColor: palette.primaryHex }}
              >
                <h3
                  className="print-doc-title text-base font-bold tracking-tight sm:text-lg"
                  style={{ color: palette.primaryHex }}
                >
                  KISI-KISI ASESMEN BERBASIS ANALISIS
                </h3>
                <p className="mt-1 text-xs font-semibold text-slate-700 sm:text-sm">
                  {safeStr(assessmentResult.metadata_asesmen.assessment_type)} ·{' '}
                  {safeStr(
                    assessmentResult.identitas_terkunci.subject_area ||
                      assessmentResult.metadata_asesmen.subject_area,
                  )}{' '}
                  · {safeStr(assessmentResult.metadata_asesmen.kelas)} (Fase{' '}
                  {safeStr(assessmentResult.metadata_asesmen.fase, 'D')})
                </p>
                <p className="mt-0.5 text-xs text-slate-500">
                  {!previewIsAnonymous && (
                    <>
                      <span>{safeStr(assessmentResult.identitas_terkunci.school_name)}</span>
                      <span className="mx-1.5" aria-hidden="true">
                        ·
                      </span>
                    </>
                  )}
                  <span>{safeStr(assessmentResult.metadata_asesmen.chapter_title)}</span>
                  <span className="mx-1.5" aria-hidden="true">
                    ·
                  </span>
                  <span>
                    Tahun Ajaran {safeStr(assessmentResult.metadata_asesmen.tahun_ajaran)} /
                    Semester {safeStr(assessmentResult.metadata_asesmen.semester)}
                  </span>
                </p>
              </div>

              {/* CP Acuan Fokus Bab pada Pratinjau Kisi-Kisi */}
              {assessmentResult.metadata_asesmen.cp_text &&
                assessmentResult.metadata_asesmen.cp_text.trim() !== '' &&
                assessmentResult.metadata_asesmen.cp_text.trim() !== '-' && (
                  <div
                    data-testid="assessment-preview-cp-text"
                    className="mt-4 rounded-xl border px-4 py-3 text-xs leading-relaxed text-slate-700"
                    style={{
                      backgroundColor: palette.tintHex,
                      borderColor: palette.borderHex,
                    }}
                  >
                    <p className="font-semibold" style={{ color: palette.primaryHex }}>
                      Capaian Pembelajaran (CP):
                    </p>
                    <div className="mt-1.5 space-y-1 text-slate-800">
                      {safeStr(assessmentResult.metadata_asesmen.cp_text)
                        .split(/\r?\n/)
                        .map((line) => line.trim())
                        .filter(Boolean)
                        .map((line, idx) => {
                          const colonIdx = line.indexOf(':');
                          if (colonIdx > 0 && colonIdx <= 42) {
                            return (
                              <p key={idx}>
                                <strong className="font-semibold text-slate-900">
                                  {line.slice(0, colonIdx + 1)}
                                </strong>{' '}
                                {line.slice(colonIdx + 1).trim()}
                              </p>
                            );
                          }
                          return <p key={idx}>{line}</p>;
                        })}
                    </div>
                  </div>
                )}

              {/* Kartu Rekap Proporsi Visual */}
              <div className="mt-5 grid grid-cols-2 gap-3 lg:grid-cols-4">
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/80 p-3.5">
                  <p className="text-xs font-semibold text-emerald-900">LOTS (C1–C2)</p>
                  <p className="mt-1 text-lg font-bold tabular-nums text-emerald-800">
                    {assessmentResult.rekap_proporsi.lots_count} soal (
                    {assessmentResult.rekap_proporsi.lots_pct}%)
                  </p>
                </div>
                <div className="rounded-xl border border-amber-200 bg-amber-50/80 p-3.5">
                  <p className="text-xs font-semibold text-amber-900">MOTS (C3)</p>
                  <p className="mt-1 text-lg font-bold tabular-nums text-amber-800">
                    {assessmentResult.rekap_proporsi.mots_count} soal (
                    {assessmentResult.rekap_proporsi.mots_pct}%)
                  </p>
                </div>
                <div className="rounded-xl border border-rose-200 bg-rose-50/80 p-3.5">
                  <p className="text-xs font-semibold text-rose-900">HOTS (C4–C6)</p>
                  <p className="mt-1 text-lg font-bold tabular-nums text-rose-800">
                    {assessmentResult.rekap_proporsi.hots_count} soal (
                    {assessmentResult.rekap_proporsi.hots_pct}%)
                  </p>
                </div>
                <div
                  className="rounded-xl border p-3.5"
                  style={{
                    backgroundColor: palette.tintHex,
                    borderColor: palette.borderHex,
                  }}
                >
                  <p className="text-xs font-semibold" style={{ color: palette.primaryHex }}>
                    Total Skor Maksimal
                  </p>
                  <p
                    className="mt-1 text-lg font-bold tabular-nums"
                    style={{ color: palette.primaryHex }}
                  >
                    {assessmentResult.rekap_proporsi.skor_maksimal} poin
                  </p>
                </div>
              </div>

              {/* Tabel Kisi-Kisi Lengkap (8 Kolom) */}
              <div
                className="mt-5 overflow-x-auto rounded-2xl border"
                style={{ borderColor: palette.borderHex }}
              >
                <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                  <thead
                    data-testid="assessment-kisi-head"
                    style={{
                      backgroundColor: palette.primaryHex,
                      color: '#FFFFFF',
                    }}
                  >
                    <tr>
                      <th className="px-3 py-3 text-center font-semibold">No</th>
                      <th className="px-3 py-3 font-semibold">Tujuan Pembelajaran</th>
                      <th className="px-3 py-3 font-semibold">Materi Pokok</th>
                      <th className="px-3 py-3 font-semibold">Jenis Stimulus</th>
                      <th className="px-3 py-3 font-semibold">Indikator Soal</th>
                      <th className="px-3 py-3 text-center font-semibold">
                        Level Kognitif &amp; Bloom
                      </th>
                      <th className="px-3 py-3 text-center font-semibold">Bentuk Soal</th>
                      <th className="px-3 py-3 text-center font-semibold">Skor</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 bg-white">
                    {assessmentResult.kisi_kisi.map((row, idx) => {
                      const lvl = normalizeCognitiveLevel(
                        row.level_kognitif || row.taksonomi_bloom,
                      );
                      const bloom = safeStr(row.taksonomi_bloom, '');
                      return (
                        <tr key={`${row.nomor_soal}-${idx}`} className="hover:bg-slate-50/70">
                          <td className="px-3 py-3 text-center font-bold tabular-nums text-slate-900">
                            {row.nomor_soal ?? idx + 1}
                          </td>
                          <td className="px-3 py-3 leading-relaxed text-slate-800">
                            {safeStr(row.tujuan_pembelajaran)}
                          </td>
                          <td className="px-3 py-3 font-medium text-slate-800">
                            {safeStr(row.materi_pokok)}
                          </td>
                          <td className="px-3 py-3 text-slate-700">
                            {safeStr(row.jenis_stimulus)}
                          </td>
                          <td className="px-3 py-3 leading-relaxed text-slate-800">
                            {safeStr(row.indikator_soal)}
                          </td>
                          <td className="px-3 py-3 text-center">
                            <span
                              className={`inline-block rounded-lg border px-2 py-1 text-[11px] font-bold whitespace-nowrap ${getLevelBadgeClass(
                                lvl,
                              )}`}
                            >
                              {bloom && bloom !== '-' ? `${lvl} · ${bloom}` : lvl}
                            </span>
                          </td>
                          <td className="px-3 py-3 text-center font-medium text-slate-700 whitespace-nowrap">
                            {safeStr(row.bentuk_soal)}
                          </td>
                          <td
                            className="px-3 py-3 text-center font-bold tabular-nums"
                            style={{ color: palette.primaryHex }}
                          >
                            {Number(row.bobot_skor) || 0}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr
                      className="font-bold"
                      style={{
                        backgroundColor: palette.tintHex,
                        color: palette.primaryHex,
                      }}
                    >
                      <td colSpan={7} className="px-3 py-3 text-right">
                        Total Skor Maksimal ({assessmentResult.rekap_proporsi.total_soal} Butir Soal)
                      </td>
                      <td className="px-3 py-3 text-center tabular-nums">
                        {assessmentResult.rekap_proporsi.skor_maksimal}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>

              <SignatureBlock
                identitas={assessmentResult.identitas_terkunci}
                tanggal={safeStr(
                  effectiveAssessmentResult?.metadata_asesmen.tanggal_dibuat,
                  '',
                )}
                testId="assessment-kisi-signature"
              />
            </div>
          )}

          {/* =============================================================== */}
          {/* SUB-TAB 2: NASKAH SOAL (SIAP CETAK MURID — BERSIH TANPA KUNCI)  */}
          {/* =============================================================== */}
          {previewTab === 'paper' && (
            <div
              data-testid="assessment-preview-paper"
              data-doc-theme={themeColor}
              className="print-document-sheet rounded-3xl border border-slate-200 bg-white p-6 shadow-sm sm:p-9"
            >
              {/* Kop Lembar Ujian Resmi */}
              <div
                className="border-b-2 pb-4 text-center"
                style={{ borderBottomColor: palette.primaryHex }}
              >
                {!previewIsAnonymous && (
                  <p className="text-xs font-bold uppercase tracking-wide text-slate-800 sm:text-sm">
                    {safeStr(assessmentResult.identitas_terkunci.school_name)}
                  </p>
                )}
                <h3
                  className="print-doc-title mt-1 text-base font-bold uppercase tracking-tight sm:text-xl"
                  style={{ color: palette.primaryHex }}
                >
                  {safeStr(assessmentResult.metadata_asesmen.assessment_type)}
                </h3>
                <p className="mt-1 text-xs font-semibold text-slate-700 sm:text-sm">
                  Mata Pelajaran:{' '}
                  {safeStr(
                    assessmentResult.identitas_terkunci.subject_area ||
                      assessmentResult.metadata_asesmen.subject_area,
                  )}{' '}
                  · {safeStr(assessmentResult.metadata_asesmen.kelas)} (Fase{' '}
                  {safeStr(assessmentResult.metadata_asesmen.fase, 'D')}) · Tahun Ajaran{' '}
                  {safeStr(assessmentResult.metadata_asesmen.tahun_ajaran)}
                </p>
              </div>

              {/* Kotak Identitas Pengerjaan Murid */}
              <div
                className="mt-5 grid grid-cols-1 gap-3 rounded-xl border p-4 text-xs text-slate-800 sm:grid-cols-2 sm:text-sm"
                style={{
                  backgroundColor: palette.tintHex,
                  borderColor: palette.borderHex,
                }}
              >
                <p>
                  <strong className="font-semibold">Nama Murid:</strong>{' '}
                  ........................................................
                </p>
                <p>
                  <strong className="font-semibold">Mata Pelajaran:</strong>{' '}
                  {safeStr(
                    assessmentResult.identitas_terkunci.subject_area ||
                      assessmentResult.metadata_asesmen.subject_area,
                  )}
                </p>
                <p>
                  <strong className="font-semibold">Kelas / No. Absen:</strong>{' '}
                  ........................................
                </p>
                <p>
                  <strong className="font-semibold">Alokasi Waktu:</strong>{' '}
                  {safeStr(assessmentResult.metadata_asesmen.alokasi_waktu)}
                </p>
                <p className="sm:col-span-2">
                  <strong className="font-semibold">Bab / Lingkup Materi:</strong>{' '}
                  {safeStr(assessmentResult.metadata_asesmen.chapter_title)}
                </p>
              </div>

              {/* Petunjuk Umum */}
              <div
                className="mt-5 rounded-xl border bg-white p-4"
                style={{ borderColor: palette.borderHex }}
              >
                <p
                  className="text-xs font-bold uppercase tracking-wide"
                  style={{ color: palette.primaryHex }}
                >
                  Petunjuk Umum:
                </p>
                <ol className="mt-2 list-decimal space-y-1 pl-5 text-xs leading-relaxed text-slate-700 sm:text-sm">
                  {petunjukList.map((line, idx) => (
                    <li key={idx}>{line}</li>
                  ))}
                </ol>
              </div>

              {/* Bagian I: Pilihan Ganda */}
              {pgQuestions.length > 0 && (
                <div className="mt-7 space-y-6">
                  <div
                    className="rounded-xl px-4 py-2.5 text-sm font-bold text-white"
                    style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
                  >
                    Bagian I: Pilihan Ganda — Pilihlah satu jawaban yang paling tepat (A, B, C, atau
                    D)!
                  </div>

                  {pgQuestions.map((item) => {
                    const stim = safeStr(item.stimulus, '');
                    const opsi = item.opsi ?? {};
                    return (
                      <article
                        key={`pg-${item.nomor_soal}`}
                        data-testid={`paper-pg-item-${item.nomor_soal}`}
                        className="space-y-3 border-b border-slate-100 pb-5 last:border-b-0"
                      >
                        {stim && stim !== '-' && (
                          <div
                            className="rounded-lg border border-l-4 px-4 py-3 text-xs leading-relaxed text-slate-800 whitespace-pre-line sm:text-sm"
                            style={{
                              backgroundColor: palette.tintHex,
                              borderColor: palette.borderHex,
                              borderLeftColor: palette.primaryHex,
                            }}
                          >
                            {stim}
                          </div>
                        )}
                        <p className="text-sm font-medium leading-relaxed text-slate-900">
                          <span className="mr-1.5 font-bold tabular-nums">{item.nomor_soal}.</span>
                          {cleanItem(safeStr(item.pertanyaan))}
                        </p>
                        <div className="grid grid-cols-1 gap-1.5 pl-5 text-xs text-slate-800 sm:text-sm">
                          {(['A', 'B', 'C', 'D'] as const).map((key) => {
                            const val = safeStr(opsi[key], '');
                            if (!val || val === '-') return null;
                            return (
                              <p key={key} className="leading-relaxed">
                                <span className="mr-2 font-bold text-slate-900">{key}.</span>
                                {cleanItem(val)}
                              </p>
                            );
                          })}
                        </div>
                      </article>
                    );
                  })}
                </div>
              )}

              {/* Bagian II: Uraian */}
              {essayQuestions.length > 0 && (
                <div className="mt-8 space-y-6">
                  <div
                    className="rounded-xl px-4 py-2.5 text-sm font-bold text-white"
                    style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
                  >
                    Bagian II: Uraian — Jawablah pertanyaan berikut secara runtut dan jelas!
                  </div>

                  {essayQuestions.map((item) => {
                    const stim = safeStr(item.stimulus, '');
                    return (
                      <article
                        key={`essay-${item.nomor_soal}`}
                        data-testid={`paper-essay-item-${item.nomor_soal}`}
                        className="space-y-3 border-b border-slate-100 pb-5 last:border-b-0"
                      >
                        {stim && stim !== '-' && (
                          <div
                            className="rounded-lg border border-l-4 px-4 py-3 text-xs leading-relaxed text-slate-800 whitespace-pre-line sm:text-sm"
                            style={{
                              backgroundColor: palette.tintHex,
                              borderColor: palette.borderHex,
                              borderLeftColor: palette.primaryHex,
                            }}
                          >
                            {stim}
                          </div>
                        )}
                        <p className="text-sm font-medium leading-relaxed text-slate-900">
                          <span className="mr-1.5 font-bold tabular-nums">{item.nomor_soal}.</span>
                          {cleanItem(safeStr(item.pertanyaan))}
                          {typeof item.bobot_skor === 'number' && item.bobot_skor > 0 && (
                            <span className="ml-2 text-xs font-normal italic tabular-nums text-slate-500">
                              (Skor maks: {item.bobot_skor})
                            </span>
                          )}
                        </p>
                      </article>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          {/* =============================================================== */}
          {/* SUB-TAB 3: KUNCI JAWABAN & PEDOMAN PENSKORAN                    */}
          {/* =============================================================== */}
          {previewTab === 'key' && (
            <div
              data-testid="assessment-preview-key"
              data-doc-theme={themeColor}
              className="print-document-sheet rounded-3xl border border-slate-200 bg-white p-5 shadow-sm sm:p-7"
            >
              <div
                className="border-b-2 pb-4 text-center"
                style={{ borderBottomColor: palette.primaryHex }}
              >
                <h3
                  className="print-doc-title text-base font-bold tracking-tight sm:text-lg"
                  style={{ color: palette.primaryHex }}
                >
                  KUNCI JAWABAN, PEMBAHASAN &amp; PEDOMAN PENSKORAN
                </h3>
                <p className="mt-1 text-xs font-semibold text-slate-700 sm:text-sm">
                  {safeStr(
                    assessmentResult.identitas_terkunci.subject_area ||
                      assessmentResult.metadata_asesmen.subject_area,
                  )}{' '}
                  · {safeStr(assessmentResult.metadata_asesmen.kelas)} ·{' '}
                  {safeStr(assessmentResult.metadata_asesmen.chapter_title)}
                </p>
              </div>

              {/* A. Tabel Kunci & Pembahasan Pilihan Ganda */}
              {pgQuestions.length > 0 && (
                <div className="mt-6">
                  <h4 className="mb-3 text-sm font-bold" style={{ color: palette.primaryHex }}>
                    A. Kunci Jawaban &amp; Pembahasan Pilihan Ganda
                  </h4>
                  <div
                    className="overflow-x-auto rounded-2xl border"
                    style={{ borderColor: palette.borderHex }}
                  >
                    <table className="min-w-full divide-y divide-slate-200 text-left text-xs">
                      <thead
                        style={{
                          backgroundColor: palette.primaryHex,
                          color: '#FFFFFF',
                        }}
                      >
                        <tr>
                          <th className="px-3 py-3 text-center font-semibold">No</th>
                          <th className="px-3 py-3 text-center font-semibold">Level</th>
                          <th className="px-3 py-3 text-center font-semibold">Kunci</th>
                          <th className="px-3 py-3 font-semibold">Pembahasan Analitis</th>
                          <th className="px-3 py-3 text-center font-semibold">Skor</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200 bg-white">
                        {pgQuestions.map((item) => {
                          const lvl = normalizeCognitiveLevel(
                            item.level_kognitif || item.taksonomi_bloom,
                          );
                          const bloom = safeStr(item.taksonomi_bloom, '');
                          return (
                            <tr key={`key-pg-${item.nomor_soal}`} className="hover:bg-slate-50/70">
                              <td className="px-3 py-3 text-center font-bold tabular-nums text-slate-900">
                                {item.nomor_soal}
                              </td>
                              <td className="px-3 py-3 text-center">
                                <span
                                  className={`inline-block rounded-lg border px-2 py-0.5 text-[11px] font-bold whitespace-nowrap ${getLevelBadgeClass(
                                    lvl,
                                  )}`}
                                >
                                  {bloom && bloom !== '-' ? `${lvl} · ${bloom}` : lvl}
                                </span>
                              </td>
                              <td
                                className="px-3 py-3 text-center text-sm font-bold"
                                style={{ color: palette.primaryHex }}
                              >
                                {safeStr(item.kunci_jawaban)}
                              </td>
                              <td className="px-3 py-3 leading-relaxed text-slate-700">
                                {safeStr(item.pembahasan || item.pedoman_penskoran)}
                              </td>
                              <td className="px-3 py-3 text-center font-bold tabular-nums text-slate-900">
                                {Number(item.bobot_skor) || 2}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* B. Kunci & Rubrik Penskoran Uraian */}
              {essayQuestions.length > 0 && (
                <div className="mt-7">
                  <h4 className="mb-3 text-sm font-bold" style={{ color: palette.primaryHex }}>
                    B. Kunci Jawaban Model &amp; Pedoman Penskoran Soal Uraian
                  </h4>
                  <div className="space-y-3">
                    {essayQuestions.map((item) => {
                      const lvl = normalizeCognitiveLevel(
                        item.level_kognitif || item.taksonomi_bloom,
                      );
                      const bloom = safeStr(item.taksonomi_bloom, '');
                      return (
                        <div
                          key={`key-essay-${item.nomor_soal}`}
                          className="rounded-2xl border p-4 text-xs sm:text-sm"
                          style={{
                            backgroundColor: palette.tintHex,
                            borderColor: palette.borderHex,
                          }}
                        >
                          <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                            <div className="flex items-center gap-2">
                              <span
                                className="font-bold"
                                style={{ color: palette.primaryHex }}
                              >
                                Soal Uraian No. {item.nomor_soal}
                              </span>
                              <span
                                className={`inline-block rounded-lg border px-2 py-0.5 text-[11px] font-bold whitespace-nowrap ${getLevelBadgeClass(
                                  lvl,
                                )}`}
                              >
                                {bloom && bloom !== '-' ? `${lvl} · ${bloom}` : lvl}
                              </span>
                            </div>
                            <span
                              className="font-bold tabular-nums"
                              style={{ color: palette.primaryHex }}
                            >
                              Skor Maks: {Number(item.bobot_skor) || 5}
                            </span>
                          </div>

                          <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                            <div
                              className="rounded-xl border bg-white p-3"
                              style={{ borderColor: palette.borderHex }}
                            >
                              <p className="mb-1 text-xs font-bold text-slate-800">
                                Kunci Jawaban Model:
                              </p>
                              <p className="leading-relaxed text-slate-700 whitespace-pre-line">
                                {safeStr(item.kunci_jawaban)}
                              </p>
                            </div>
                            <div
                              className="rounded-xl border bg-white p-3"
                              style={{ borderColor: palette.borderHex }}
                            >
                              <p className="mb-1 text-xs font-bold text-slate-800">
                                Pedoman Pembagian Skor:
                              </p>
                              <p className="leading-relaxed text-slate-700 whitespace-pre-line">
                                {safeStr(item.pedoman_penskoran || item.pembahasan)}
                              </p>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Kotak Rumus Penilaian Akhir */}
              <div
                data-testid="assessment-grading-formula"
                className="mt-6 flex items-start gap-3 rounded-2xl border p-4 text-xs sm:text-sm"
                style={{
                  backgroundColor: palette.tintHex,
                  borderColor: palette.borderHex,
                  color: palette.primaryHex,
                }}
              >
                <ShieldCheck
                  className="mt-0.5 h-5 w-5 shrink-0"
                  style={{ color: palette.primaryHex }}
                  aria-hidden="true"
                />
                <div>
                  <p className="font-bold" style={{ color: palette.primaryHex }}>
                    Rumus Penilaian Akhir Murid
                  </p>
                  <p
                    className="mt-1 font-semibold tabular-nums"
                    style={{ color: palette.primaryHex }}
                  >
                    Nilai Akhir = (Skor Perolehan / Skor Maksimal) × 100
                  </p>
                  <p className="mt-0.5 text-xs tabular-nums text-slate-700">
                    Total Skor Maksimal Paket ini: {assessmentResult.rekap_proporsi.skor_maksimal}{' '}
                    poin ({assessmentResult.rekap_proporsi.jumlah_pg} PG +{' '}
                    {assessmentResult.rekap_proporsi.jumlah_uraian} Uraian).
                  </p>
                </div>
              </div>

              <SignatureBlock
                identitas={assessmentResult.identitas_terkunci}
                tanggal={safeStr(
                  effectiveAssessmentResult?.metadata_asesmen.tanggal_dibuat,
                  '',
                )}
                testId="assessment-key-signature"
              />
            </div>
          )}
        </section>
      )}
    </div>
  );
};
