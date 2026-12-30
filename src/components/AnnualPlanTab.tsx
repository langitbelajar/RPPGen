import { useEffect, useMemo, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CalendarRange,
  Loader2,
} from 'lucide-react';
import type {
  CurriculumEdition,
  GenerateAnnualPlanResponse,
  SchoolProfile,
  TeacherStoredSession,
} from '../types';
import {
  SessionExpiredError,
  generateAnnualPlan,
  saveSchoolProfile,
} from '../services/api';
import {
  extractAnnualGradeRef,
  formatSignaturePlaceAndDate,
  formatTodayIndonesian,
  getSavedJpPerWeek,
  mergeSchoolProfilePreservingMeta,
  normalizeAppSettings,
  normalizeIdentitas,
  normalizeQuota,
} from '../utils/helpers';
import { downloadAnnualWord } from '../utils/AnnualExportBuilder';
import { AnnualPlanPreview } from './AnnualPlanPreview';
import { CurriculumEditionToggle } from './CurriculumEditionToggle';

interface AnnualPlanTabProps {
  session: TeacherStoredSession;
  curriculumEdition: CurriculumEdition;
  isSwitchingEdition?: boolean;
  onChangeCurriculumEdition: (edition: CurriculumEdition) => void;
  onUpdateSession: (updater: (prev: TeacherStoredSession) => TeacherStoredSession) => void;
  onForceLogout: (message: string) => void;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

const GRADE_OPTIONS: readonly (7 | 8 | 9)[] = [7, 8, 9];
const QUICK_JP_WEEK_OPTIONS: readonly number[] = [2, 3, 4, 5, 6];

const LOADING_STAGES: readonly string[] = [
  'Menarik Master CP & Bab Ganjil-Genap dari database...',
  'Menyusun Pemetaan TP, ATP, Prota & Matriks Promes 1 Tahun...',
];

export function AnnualPlanTab({
  session,
  curriculumEdition,
  isSwitchingEdition = false,
  onChangeCurriculumEdition,
  onUpdateSession,
  onForceLogout,
  onNotify,
}: AnnualPlanTabProps) {
  const savedJpPerWeek = getSavedJpPerWeek(session.school_profile);

  const [gradeLevel, setGradeLevel] = useState<7 | 8 | 9>(7);
  const [jpPerWeek, setJpPerWeek] = useState<number>(savedJpPerWeek);
  const [weeksGanjil, setWeeksGanjil] = useState<number>(18);
  const [weeksGenap, setWeeksGenap] = useState<number>(16);
  const [calendarNote, setCalendarNote] = useState<string>('');

  const [isGenerating, setIsGenerating] = useState(false);
  const [loadingStageIndex, setLoadingStageIndex] = useState(0);
  const [formError, setFormError] = useState<string | null>(null);

  const [annualResult, setAnnualResult] = useState<GenerateAnnualPlanResponse | null>(null);
  const [autoWordFilename, setAutoWordFilename] = useState<string | null>(null);
  const [syncedNotice, setSyncedNotice] = useState<string | null>(null);

  const previewRef = useRef<HTMLDivElement | null>(null);
  const baseAnnualDateRef = useRef<string>('');

  // Sync jpPerWeek automatically whenever teacher updates default_jp_per_week from setup modal/header
  useEffect(() => {
    setJpPerWeek(savedJpPerWeek);
  }, [savedJpPerWeek]);

  // Staged loading copy cycle during backend generation
  useEffect(() => {
    if (!isGenerating) {
      setLoadingStageIndex(0);
      return;
    }
    const timer = window.setTimeout(() => {
      setLoadingStageIndex(1);
    }, 1800);
    return () => window.clearTimeout(timer);
  }, [isGenerating]);

  const safeJpPerWeek = Math.max(1, Math.min(12, Math.round(jpPerWeek) || 1));
  const safeWeeksGanjil = Math.max(10, Math.min(22, Math.round(weeksGanjil) || 10));
  const safeWeeksGenap = Math.max(10, Math.min(22, Math.round(weeksGenap) || 10));

  const calcJpGanjil = safeJpPerWeek * safeWeeksGanjil;
  const calcJpGenap = safeJpPerWeek * safeWeeksGenap;
  const calcJpTotal = calcJpGanjil + calcJpGenap;

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setFormError(null);

    if (session.quota.remaining < 1) {
      setFormError(
        `Sisa kuota Anda saat ini (${session.quota.remaining}) belum mencukupi untuk menyusun paket administrasi tahunan (membutuhkan 1 kuota). Silakan hubungi Admin untuk penambahan atau reset kuota.`,
      );
      return;
    }

    setIsGenerating(true);
    setLoadingStageIndex(0);
    setAutoWordFilename(null);
    setSyncedNotice(null);

    const formattedToday = formatTodayIndonesian();

    try {
      const res = await generateAnnualPlan(session.session_token, {
        grade_level: gradeLevel,
        jp_per_week: safeJpPerWeek,
        effective_weeks_ganjil: safeWeeksGanjil,
        effective_weeks_genap: safeWeeksGenap,
        extra_note: calendarNote.trim(),
        curriculum_edition: curriculumEdition,
      });

      const rawAnnualDate = res.metadata_tahunan?.tanggal_dibuat || formattedToday;
      baseAnnualDateRef.current = rawAnnualDate;
      const resolvedSignatureDate = formatSignaturePlaceAndDate(
        session.school_profile,
        rawAnnualDate,
      );

      const enriched: GenerateAnnualPlanResponse = {
        ...res,
        identitas_terkunci: normalizeIdentitas(
          res.identitas_terkunci ?? session.identitas_terkunci,
        ),
        app_settings: res.app_settings
          ? normalizeAppSettings(res.app_settings)
          : session.app_settings,
        metadata_tahunan: {
          kelas: res.metadata_tahunan?.kelas || `Kelas ${gradeLevel} (Fase D)`,
          grade_level: res.metadata_tahunan?.grade_level ?? gradeLevel,
          tahun_ajaran:
            res.metadata_tahunan?.tahun_ajaran || session.app_settings.academic_year,
          semester_aktif:
            res.metadata_tahunan?.semester_aktif || session.app_settings.active_semester,
          jp_per_minggu: res.metadata_tahunan?.jp_per_minggu ?? safeJpPerWeek,
          pekan_efektif_ganjil:
            res.metadata_tahunan?.pekan_efektif_ganjil ?? safeWeeksGanjil,
          pekan_efektif_genap:
            res.metadata_tahunan?.pekan_efektif_genap ?? safeWeeksGenap,
          total_jp_ganjil: res.metadata_tahunan?.total_jp_ganjil ?? calcJpGanjil,
          total_jp_genap: res.metadata_tahunan?.total_jp_genap ?? calcJpGenap,
          total_jp_tahun: res.metadata_tahunan?.total_jp_tahun ?? calcJpTotal,
          tanggal_dibuat: resolvedSignatureDate,
        },
        dokumen: res.dokumen ?? {},
        audit_warnings: Array.isArray(res.audit_warnings) ? res.audit_warnings : [],
      };

      setAnnualResult(enriched);

      // Extract chapter JP & TP references for automatic RPPM sync (preserving onboarding_confirmed & default_jp_per_week)
      const gradeRef = extractAnnualGradeRef(enriched);
      const gradeKey = String(enriched.metadata_tahunan.grade_level);
      const hasExtractedRefs = gradeRef.chapters.length > 0;
      const updatedSchoolProfile: SchoolProfile = hasExtractedRefs
        ? mergeSchoolProfilePreservingMeta(session.school_profile, {
            annual_plan_refs: {
              ...(session.school_profile?.annual_plan_refs || {}),
              [gradeKey]: gradeRef,
            },
          })
        : session.school_profile;

      // Update quota & annual_plan_refs immediately in React state + localStorage
      onUpdateSession((prev) => ({
        ...prev,
        identitas_terkunci: res.identitas_terkunci
          ? normalizeIdentitas(res.identitas_terkunci)
          : prev.identitas_terkunci,
        quota: res.quota
          ? normalizeQuota(res.quota)
          : {
              limit: prev.quota.limit,
              used: prev.quota.used + 1,
              remaining: Math.max(0, prev.quota.remaining - 1),
            },
        school_profile: hasExtractedRefs
          ? mergeSchoolProfilePreservingMeta(prev.school_profile, {
              annual_plan_refs: {
                ...(prev.school_profile?.annual_plan_refs || {}),
                [gradeKey]: gradeRef,
              },
            })
          : prev.school_profile,
      }));

      // Sync annual_plan_refs to backend in background via save_school_profile
      if (hasExtractedRefs) {
        const syncMsg = `Rujukan alokasi JP per Bab Kelas ${enriched.metadata_tahunan.grade_level} berhasil disinkronkan ke menu Buat RPPM.`;
        setSyncedNotice(syncMsg);
        void saveSchoolProfile(session.session_token, updatedSchoolProfile).catch((syncErr) => {
          if (syncErr instanceof SessionExpiredError) {
            onForceLogout(syncErr.message);
          }
        });
      }

      // Auto-download Word (.docx); Excel button stands prominently beside it
      try {
        const wordFilename = await downloadAnnualWord(enriched);
        setAutoWordFilename(wordFilename);
        onNotify(
          'success',
          hasExtractedRefs
            ? `Paket CP–TP–ATP selesai & Word otomatis diunduh. Rujukan alokasi JP per Bab Kelas ${enriched.metadata_tahunan.grade_level} berhasil disinkronkan ke menu Buat RPPM.`
            : `Paket CP–TP–ATP, Prota & Promes selesai! Word resmi (${wordFilename}) otomatis diunduh.`,
        );
      } catch {
        onNotify(
          'error',
          'Paket administrasi tahunan selesai disusun, tetapi unduhan Word otomatis gagal. Gunakan tombol unduh di bawah.',
        );
      }

      window.setTimeout(() => {
        previewRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 150);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      setFormError(
        err instanceof Error
          ? err.message
          : 'Gagal menyusun paket administrasi tahunan. Silakan coba kembali.',
      );
    } finally {
      setIsGenerating(false);
    }
  }

  const effectiveAnnualResult = useMemo<GenerateAnnualPlanResponse | null>(() => {
    if (!annualResult) return null;
    const liveSignatureDate = formatSignaturePlaceAndDate(
      session.school_profile,
      baseAnnualDateRef.current || annualResult.metadata_tahunan.tanggal_dibuat,
    );
    return {
      ...annualResult,
      metadata_tahunan: {
        ...annualResult.metadata_tahunan,
        tanggal_dibuat: liveSignatureDate,
      },
    };
  }, [annualResult, session.school_profile]);

  return (
    <div className="animate-fade-in">
      <div className="no-print">
        <div className="mb-6 border-b border-slate-200/80 pb-5">
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            CP–TP–ATP, Program Tahunan (Prota) &amp; Program Semester (Promes)
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Susun paket administrasi pembelajaran 1 tahun penuh untuk murid SMP (Fase D) dalam satu langkah — siap ekspor ke Excel Editable (.xlsx), Word Resmi A4 Landscape (.docx), dan PDF.
          </p>
        </div>

        {/* Ringkasan Identitas Terkunci (Read-Only, Unboxed Metadata Discipline) */}
        <div
          data-testid="annual-locked-summary"
          className="mb-5 flex flex-wrap items-center gap-x-6 gap-y-2 rounded-2xl border border-indigo-200/75 bg-white/80 px-5 py-3.5 text-sm text-slate-800"
        >
          <div>
            <span className="text-xs font-medium text-slate-500">Mata Pelajaran: </span>
            <strong className="font-semibold text-indigo-950">
              {session.identitas_terkunci.subject_area || '-'}
            </strong>
          </div>
          <span className="hidden text-slate-300 sm:inline" aria-hidden="true">
            ·
          </span>
          <div>
            <span className="text-xs font-medium text-slate-500">Satuan Pendidikan: </span>
            <strong className="font-semibold text-slate-900">
              {session.identitas_terkunci.school_name || '-'}
            </strong>
          </div>
          <span className="hidden text-slate-300 sm:inline" aria-hidden="true">
            ·
          </span>
          <div>
            <span className="text-xs font-medium text-slate-500">Tahun Ajaran: </span>
            <strong className="font-semibold tabular-nums text-emerald-800">
              {session.app_settings.academic_year}
            </strong>
          </div>
        </div>

        {/* Formulir Input Ringkas */}
        <form
          onSubmit={handleSubmit}
          className="glass-panel rounded-3xl p-5 sm:p-7"
          noValidate
        >
          {formError && (
            <div
              role="alert"
              data-testid="annual-form-error"
              className="mb-5 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50/95 px-4 py-3 text-sm text-red-800"
            >
              <AlertCircle
                className="mt-0.5 h-4 w-4 shrink-0 text-red-600"
                aria-hidden="true"
              />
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
              helperText="Menentukan urutan Bab Ganjil–Genap yang dipakai dalam penyusunan CP–TP–ATP, Prota, dan Promes."
              testId="teacher-annual-edition-toggle"
            />

            {/* 1. Pilih Tingkat Kelas */}
            <div>
              <span className="mb-2 block text-sm font-semibold text-slate-800">
                1. Pilih Tingkat Kelas (Fase D)
              </span>
              <div
                role="group"
                aria-label="Pilih tingkat kelas"
                className="flex flex-wrap gap-2"
              >
                {GRADE_OPTIONS.map((grade) => {
                  const active = gradeLevel === grade;
                  return (
                    <button
                      key={grade}
                      type="button"
                      disabled={isGenerating}
                      onClick={() => setGradeLevel(grade)}
                      className={`rounded-xl border px-5 py-2.5 text-sm font-semibold tabular-nums transition-colors whitespace-nowrap ${
                        active
                          ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                          : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                      }`}
                    >
                      Kelas {grade}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* 2. Alokasi JP per Minggu */}
            <div>
              <label
                htmlFor="annual-jp-per-week"
                className="mb-2 block text-sm font-semibold text-slate-800"
              >
                2. Alokasi JP per Minggu
              </label>
              <div className="flex flex-wrap items-center gap-2">
                {QUICK_JP_WEEK_OPTIONS.map((jp) => {
                  const active = safeJpPerWeek === jp;
                  return (
                    <button
                      key={jp}
                      type="button"
                      disabled={isGenerating}
                      onClick={() => setJpPerWeek(jp)}
                      className={`rounded-xl border px-3.5 py-2 text-xs font-semibold tabular-nums transition-colors whitespace-nowrap sm:text-sm ${
                        active
                          ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                          : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                      }`}
                    >
                      {jp} JP
                    </button>
                  );
                })}
                <div className="flex items-center gap-2 pl-1">
                  <input
                    id="annual-jp-per-week"
                    data-testid="input-annual-jp-week"
                    aria-label="Alokasi JP per Minggu (1 sampai 12)"
                    type="number"
                    min={1}
                    max={12}
                    disabled={isGenerating}
                    value={jpPerWeek}
                    onChange={(e) => {
                      const val = Number(e.target.value);
                      if (!Number.isNaN(val)) {
                        setJpPerWeek(Math.max(1, Math.min(12, Math.round(val))));
                      }
                    }}
                    className="w-20 rounded-xl border border-slate-300/90 bg-white px-3 py-2 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  />
                  <span className="text-xs font-medium text-slate-500">JP / minggu (1–12)</span>
                  <span
                    data-testid="annual-jp-auto-label"
                    className="rounded-md border border-emerald-200/80 bg-emerald-50/80 px-2 py-0.5 text-[11px] font-medium text-emerald-800"
                  >
                    Otomatis dari pengaturan awal (tetap dapat disesuaikan manual)
                  </span>
                </div>
              </div>
            </div>

            {/* 3 & 4. Pekan Efektif Ganjil & Genap */}
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label
                  htmlFor="annual-weeks-ganjil"
                  className="mb-1.5 block text-sm font-semibold text-slate-800"
                >
                  3. Pekan Efektif Semester Ganjil
                </label>
                <div className="flex items-center gap-2.5">
                  <input
                    id="annual-weeks-ganjil"
                    data-testid="input-weeks-ganjil"
                    type="number"
                    min={10}
                    max={22}
                    disabled={isGenerating}
                    value={weeksGanjil}
                    onChange={(e) => {
                      const val = Number(e.target.value);
                      if (!Number.isNaN(val)) {
                        setWeeksGanjil(val);
                      }
                    }}
                    onBlur={() => setWeeksGanjil(safeWeeksGanjil)}
                    className="w-28 rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  />
                  <span className="text-xs font-medium text-slate-500">
                    pekan efektif (10–22, Juli–Desember)
                  </span>
                </div>
              </div>

              <div>
                <label
                  htmlFor="annual-weeks-genap"
                  className="mb-1.5 block text-sm font-semibold text-slate-800"
                >
                  4. Pekan Efektif Semester Genap
                </label>
                <div className="flex items-center gap-2.5">
                  <input
                    id="annual-weeks-genap"
                    data-testid="input-weeks-genap"
                    type="number"
                    min={10}
                    max={22}
                    disabled={isGenerating}
                    value={weeksGenap}
                    onChange={(e) => {
                      const val = Number(e.target.value);
                      if (!Number.isNaN(val)) {
                        setWeeksGenap(val);
                      }
                    }}
                    onBlur={() => setWeeksGenap(safeWeeksGenap)}
                    className="w-28 rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  />
                  <span className="text-xs font-medium text-slate-500">
                    pekan efektif (10–22, Januari–Juni)
                  </span>
                </div>
              </div>
            </div>

            {/* 5. Kotak Kalkulasi Otomatis (Real-time) */}
            <div
              data-testid="annual-realtime-calc"
              className="grid grid-cols-1 gap-3 rounded-2xl border border-emerald-200/90 bg-emerald-50/75 p-4 sm:grid-cols-3"
            >
              <div>
                <p className="text-xs font-medium text-emerald-900">
                  Semester Ganjil ({safeWeeksGanjil} pekan × {safeJpPerWeek} JP)
                </p>
                <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                  Semester Ganjil: {calcJpGanjil} JP
                </p>
              </div>
              <div className="sm:border-l sm:border-emerald-200 sm:pl-4">
                <p className="text-xs font-medium text-emerald-900">
                  Semester Genap ({safeWeeksGenap} pekan × {safeJpPerWeek} JP)
                </p>
                <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                  Semester Genap: {calcJpGenap} JP
                </p>
              </div>
              <div className="sm:border-l sm:border-emerald-200 sm:pl-4">
                <p className="text-xs font-medium text-emerald-900">
                  Akumulasi Efektif ({safeWeeksGanjil + safeWeeksGenap} pekan)
                </p>
                <p className="mt-0.5 text-base font-bold tabular-nums text-indigo-950">
                  Total 1 Tahun Ajaran: {calcJpTotal} JP
                </p>
              </div>
            </div>

            {/* 6. Catatan Kalender Sekolah (Opsional) */}
            <div>
              <label
                htmlFor="annual-calendar-note"
                className="mb-1.5 block text-sm font-semibold text-slate-800"
              >
                5. Catatan Kalender Sekolah{' '}
                <span className="font-normal text-slate-500">(Opsional)</span>
              </label>
              <input
                id="annual-calendar-note"
                data-testid="input-calendar-note"
                type="text"
                disabled={isGenerating}
                value={calendarNote}
                onChange={(e) => setCalendarNote(e.target.value)}
                placeholder="Misal: MPLS minggu ke-2 Juli, Sumatif Tengah Semester akhir September, libur akhir semester Desember"
                className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
              />
            </div>

            {/* Staged Loading Progress */}
            {isGenerating && (
              <div
                role="status"
                aria-live="polite"
                data-testid="annual-loading-status"
                className="rounded-xl border border-indigo-200 bg-indigo-50/85 p-4"
              >
                <div className="flex items-center gap-3">
                  <Loader2
                    className="h-5 w-5 shrink-0 animate-spin text-indigo-800"
                    aria-hidden="true"
                  />
                  <div>
                    <p className="text-sm font-semibold text-indigo-950">
                      {LOADING_STAGES[loadingStageIndex]}
                    </p>
                    <p className="mt-0.5 text-xs text-indigo-800/80">
                      Menyesuaikan alokasi {calcJpTotal} JP untuk Kelas {gradeLevel} (Fase D)...
                    </p>
                  </div>
                </div>
              </div>
            )}

            {/* Primary Submit Action */}
            <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200/80 pt-5 sm:flex-row sm:items-center">
              <p className="text-xs text-slate-600">
                Dokumen Word resmi (.docx) otomatis terunduh saat selesai, disertai tombol unduh Excel Editable (.xlsx) untuk penyuntingan angka JP.
              </p>
              <button
                type="submit"
                disabled={isGenerating}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-950/15 transition-all hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
              >
                {isGenerating ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    <span>Menyusun Paket Tahunan...</span>
                  </>
                ) : (
                  <>
                    <CalendarRange className="h-4 w-4" aria-hidden="true" />
                    <span>Buat Paket CP–TP–ATP, Prota &amp; Promes (1 Kuota)</span>
                  </>
                )}
              </button>
            </div>
          </div>
        </form>
      </div>

      {/* ================================================================= */}
      {/* AREA PRATINJAU HASIL & EKSPOR (3 SUB-TAB)                         */}
      {/* ================================================================= */}
      {effectiveAnnualResult && (
        <AnnualPlanPreview
          annualResult={effectiveAnnualResult}
          autoWordFilename={autoWordFilename}
          syncedNotice={syncedNotice}
          fallbackJpPerWeek={safeJpPerWeek}
          fallbackWeeksGanjil={safeWeeksGanjil}
          fallbackWeeksGenap={safeWeeksGenap}
          previewRef={previewRef}
          onNotify={onNotify}
        />
      )}
    </div>
  );
}
