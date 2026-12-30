import { useEffect, useMemo, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  CalendarRange,
  ChevronDown,
  ChevronUp,
  ClipboardCheck,
  Clock,
  FileText,
  Info,
  Loader2,
  Minus,
  Plus,
  RotateCcw,
  ShieldCheck,
  SlidersHorizontal,
  Sparkles,
} from 'lucide-react';
import type {
  AppSettings,
  CurriculumEdition,
  CurriculumMasterItem,
  DominantVibe,
  GenerateAnnualPlanResponse,
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  InternetInClassroom,
  ProjectorAvailability,
  SchoolProfileOverrideInput,
  SemesterType,
  StudentDevicePolicy,
  VirtualClassroomInput,
} from '../types';
import {
  SessionExpiredError,
  generateAnnualPlan,
  generateMeetingRppm,
  generateRppmHeader,
} from '../services/api';
import {
  DEVICE_POLICY_OPTIONS,
  DOMINANT_VIBE_OPTIONS,
  INTERNET_OPTIONS,
  PROJECTOR_OPTIONS,
  applyJpPattern,
  calculateTotalMinutes,
  clampJp,
  computeRecommendedMeetings,
  distributeJpToMeetings,
  filterCurriculumByEdition,
  flattenChaptersForGrade,
  getDefaultJpForSubject,
  getDominantVibeLabel,
  getUniqueCurriculumSubjects,
  normalizeAppSettings,
  normalizeIdentitas,
  predictChapterTargetJP,
  resizeJpPerMeeting,
  sumJpPerMeeting,
  type JpPatternType,
} from '../utils/helpers';
import { downloadFullChapterRppmDocx } from '../utils/DocxBuilder';
import { downloadAnnualWord } from '../utils/AnnualExportBuilder';
import { MeetingResultPreview } from './MeetingResultPreview';
import { AnnualPlanPreview } from './AnnualPlanPreview';
import { AssessmentBuilderTab } from './AssessmentBuilderTab';
import { CurriculumEditionToggle } from './CurriculumEditionToggle';
import { extractRelevantCpForChapter } from '../utils/cpClauseFilter';
import { CpPreviewBox } from './CpPreviewBox';

interface AdminGeneratorTabProps {
  sessionToken: string;
  curriculum: CurriculumMasterItem[];
  appSettings: AppSettings;
  onForceLogout: (message: string) => void;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

type GeneratorSubMode = 'rppm' | 'annual' | 'assessment';

const GRADE_OPTIONS: readonly (7 | 8 | 9)[] = [7, 8, 9];
const QUICK_JP_WEEK_OPTIONS: readonly number[] = [2, 3, 4, 5, 6];
const QUICK_WEEK_MULTIPLIERS: readonly number[] = [1, 2, 3, 4, 5, 6];
const QUICK_MEETING_COUNTS: readonly number[] = [1, 2, 3, 4, 5, 6];

const ANNUAL_LOADING_STAGES: readonly string[] = [
  'Menarik Master CP & Bab Ganjil-Genap untuk mata pelajaran terpilih...',
  'Menyusun Pemetaan TP, ATP, Prota & Matriks Promes 1 Tahun (Tanpa Identitas)...',
];

export function AdminGeneratorTab({
  sessionToken,
  curriculum,
  appSettings,
  onForceLogout,
  onNotify,
}: AdminGeneratorTabProps) {
  const [subMode, setSubMode] = useState<GeneratorSubMode>('rppm');
  const [selectedEdition, setSelectedEdition] = useState<CurriculumEdition>('cp_baru');

  const subjectOptions = useMemo(
    () => getUniqueCurriculumSubjects(curriculum),
    [curriculum],
  );

  // =========================================================================
  // SUB-MODE A: BUAT RPPM 1 BAB + LKM (ADMIN — TANPA IDENTITAS)
  // =========================================================================
  const [rppmSubject, setRppmSubject] = useState<string>(subjectOptions[0] ?? 'Matematika');
  const [rppmGrade, setRppmGrade] = useState<7 | 8 | 9>(8);
  const [rppmSemester, setRppmSemester] = useState<SemesterType>(appSettings.active_semester);
  const [selectedChapterKey, setSelectedChapterKey] = useState<string>('');

  const [rppmJpPerWeek, setRppmJpPerWeek] = useState<number>(() =>
    getDefaultJpForSubject(subjectOptions[0] ?? 'Matematika'),
  );
  const [targetBabJp, setTargetBabJp] = useState<number>(
    getDefaultJpForSubject(subjectOptions[0] ?? 'Matematika') * 4,
  );
  const [targetBabJpInput, setTargetBabJpInput] = useState<string>(
    String(getDefaultJpForSubject(subjectOptions[0] ?? 'Matematika') * 4),
  );
  const [jumlahPertemuan, setJumlahPertemuan] = useState<number>(4);
  const [jpPerMeeting, setJpPerMeeting] = useState<number[]>([5, 5, 5, 5]);
  const [activeJpPattern, setActiveJpPattern] = useState<JpPatternType>('even');

  // Pengaturan Kelas & Sarana Simulasi (Accordion)
  const [simOpen, setSimOpen] = useState<boolean>(false);
  const [simStudentCount, setSimStudentCount] = useState<number>(32);
  const [simVibe, setSimVibe] = useState<DominantVibe>('kolaboratif_mandiri');
  const [simProjector, setSimProjector] = useState<ProjectorAvailability>('shared_limited');
  const [simInternet, setSimInternet] = useState<InternetInClassroom>('none');
  const [simDevicePolicy, setSimDevicePolicy] = useState<StudentDevicePolicy>('limited');
  const [rppmExtraNote, setRppmExtraNote] = useState<string>('');
  const [effectiveRppmCpSelection, setEffectiveRppmCpSelection] = useState<{
    key: string;
    text: string;
  } | null>(null);

  // Generation State — Sub-Mode A
  const [isGeneratingRppm, setIsGeneratingRppm] = useState<boolean>(false);
  const [rppmProgressText, setRppmProgressText] = useState<string>('');
  const [rppmProgressPct, setRppmProgressPct] = useState<number>(0);
  const [rppmError, setRppmError] = useState<string | null>(null);
  const [rppmHeader, setRppmHeader] = useState<GenerateRppmHeaderResponse | null>(null);
  const [rppmMeetings, setRppmMeetings] = useState<GeneratedMeetingResponse[]>([]);
  const [rppmAutoFilename, setRppmAutoFilename] = useState<string | null>(null);
  const rppmPreviewRef = useRef<HTMLDivElement | null>(null);

  // =========================================================================
  // SUB-MODE B: BUAT CP-TP-ATP & PROTA/PROMES (ADMIN — TANPA IDENTITAS)
  // =========================================================================
  const [annualSubject, setAnnualSubject] = useState<string>(subjectOptions[0] ?? 'Matematika');
  const [annualGrade, setAnnualGrade] = useState<7 | 8 | 9>(8);
  const [annualJpPerWeek, setAnnualJpPerWeek] = useState<number>(() =>
    getDefaultJpForSubject(subjectOptions[0] ?? 'Matematika'),
  );
  const [annualWeeksGanjil, setAnnualWeeksGanjil] = useState<number>(18);
  const [annualWeeksGenap, setAnnualWeeksGenap] = useState<number>(16);
  const [annualNote, setAnnualNote] = useState<string>('');

  const [isGeneratingAnnual, setIsGeneratingAnnual] = useState<boolean>(false);
  const [annualLoadingStage, setAnnualLoadingStage] = useState<number>(0);
  const [annualError, setAnnualError] = useState<string | null>(null);
  const [annualResult, setAnnualResult] = useState<GenerateAnnualPlanResponse | null>(null);
  const [annualAutoFilename, setAnnualAutoFilename] = useState<string | null>(null);
  const annualPreviewRef = useRef<HTMLDivElement | null>(null);

  // Ensure selected subjects stay valid when Master CP loads asynchronously
  useEffect(() => {
    if (subjectOptions.length === 0) return;
    if (!subjectOptions.includes(rppmSubject)) {
      const nextSub = subjectOptions[0];
      setRppmSubject(nextSub);
      setRppmJpPerWeek(getDefaultJpForSubject(nextSub));
    }
    if (!subjectOptions.includes(annualSubject)) {
      const nextSub = subjectOptions[0];
      setAnnualSubject(nextSub);
      setAnnualJpPerWeek(getDefaultJpForSubject(nextSub));
    }
  }, [subjectOptions, rppmSubject, annualSubject]);

  // Sync default semester with appSettings on first update
  useEffect(() => {
    setRppmSemester(appSettings.active_semester);
  }, [appSettings.active_semester]);

  // Staged loading copy for Annual Plan
  useEffect(() => {
    if (!isGeneratingAnnual) {
      setAnnualLoadingStage(0);
      return;
    }
    const timer = window.setTimeout(() => setAnnualLoadingStage(1), 1800);
    return () => window.clearTimeout(timer);
  }, [isGeneratingAnnual]);

  // Filter curriculum strictly to chosen subject & edition for accurate Bab list & Target JP prediction
  const rppmSubjectCurriculum = useMemo(
    () => filterCurriculumByEdition(curriculum, selectedEdition, rppmSubject),
    [curriculum, selectedEdition, rppmSubject],
  );

  const chapterOptions = useMemo(
    () => flattenChaptersForGrade(rppmSubjectCurriculum, rppmGrade, rppmSemester),
    [rppmSubjectCurriculum, rppmGrade, rppmSemester],
  );

  const selectedChapter = useMemo(
    () => chapterOptions.find((ch) => ch.key === selectedChapterKey) ?? chapterOptions[0] ?? null,
    [chapterOptions, selectedChapterKey],
  );

  useEffect(() => {
    if (chapterOptions.length === 0) {
      setSelectedChapterKey('');
      return;
    }
    if (!chapterOptions.some((ch) => ch.key === selectedChapterKey)) {
      setSelectedChapterKey(chapterOptions[0].key);
    }
  }, [chapterOptions, selectedChapterKey]);

  const safeRppmJpPerWeek = Math.max(1, Math.min(12, Math.round(rppmJpPerWeek) || 4));

  const chapterPrediction = useMemo(
    () =>
      predictChapterTargetJP(
        rppmGrade,
        selectedChapter?.chapterTitle ?? '',
        rppmSubjectCurriculum,
        rppmSemester,
        safeRppmJpPerWeek,
      ),
    [
      rppmGrade,
      selectedChapter?.chapterTitle,
      rppmSubjectCurriculum,
      rppmSemester,
      safeRppmJpPerWeek,
    ],
  );

  // Auto-apply predicted Target Total JP Bab & meetings whenever subject, grade, semester, chapter, or JP/week changes
  useEffect(() => {
    const predictedJp = chapterPrediction.total_jp;
    const recMeetings = computeRecommendedMeetings(predictedJp, safeRppmJpPerWeek);
    setTargetBabJp(predictedJp);
    setTargetBabJpInput(String(predictedJp));
    setJumlahPertemuan(recMeetings);
    setJpPerMeeting(distributeJpToMeetings(predictedJp, recMeetings, 'even'));
    setActiveJpPattern('even');
  }, [
    rppmSubject,
    rppmGrade,
    rppmSemester,
    selectedChapter?.key,
    safeRppmJpPerWeek,
    chapterPrediction.total_jp,
  ]);

  const totalAllocatedJp = sumJpPerMeeting(jpPerMeeting);
  const totalAllocatedMinutes = calculateTotalMinutes(totalAllocatedJp, 40);
  const jpDiffFromTarget = totalAllocatedJp - targetBabJp;

  function handleChangeRppmSubject(nextSubject: string) {
    setRppmSubject(nextSubject);
    setRppmJpPerWeek(getDefaultJpForSubject(nextSubject));
  }

  function handleChangeAnnualSubject(nextSubject: string) {
    setAnnualSubject(nextSubject);
    setAnnualJpPerWeek(getDefaultJpForSubject(nextSubject));
  }

  function applyTargetBabJp(nextJpRaw: number) {
    const safeJp = Math.max(safeRppmJpPerWeek, Math.min(120, Math.round(nextJpRaw) || safeRppmJpPerWeek));
    const recMeetings = computeRecommendedMeetings(safeJp, safeRppmJpPerWeek);
    setTargetBabJp(safeJp);
    setTargetBabJpInput(String(safeJp));
    setJumlahPertemuan(recMeetings);
    setJpPerMeeting(distributeJpToMeetings(safeJp, recMeetings, 'even'));
    setActiveJpPattern('even');
  }

  function handleChangeJumlahPertemuan(nextCountRaw: number) {
    const nextCount = Math.max(1, Math.min(10, Math.round(nextCountRaw) || 1));
    setJumlahPertemuan(nextCount);
    if (activeJpPattern === 'even') {
      setJpPerMeeting(distributeJpToMeetings(targetBabJp, nextCount, 'even'));
    } else {
      setJpPerMeeting((prev) => resizeJpPerMeeting(prev, nextCount, activeJpPattern));
    }
  }

  function handleApplyJpPattern(pattern: Exclude<JpPatternType, 'custom'>) {
    setActiveJpPattern(pattern);
    if (pattern === 'even') {
      setJpPerMeeting(distributeJpToMeetings(targetBabJp, jumlahPertemuan, 'even'));
      return;
    }
    if (pattern === '3_2' || pattern === '2_3') {
      const split = distributeJpToMeetings(
        targetBabJp,
        undefined,
        pattern === '3_2' ? '3+2' : '2+3',
      );
      setJumlahPertemuan(split.length);
      setJpPerMeeting(split);
      return;
    }
    setJpPerMeeting(applyJpPattern(jumlahPertemuan, pattern));
  }

  function handleChangeSingleMeetingJp(index: number, rawVal: number) {
    const val = clampJp(rawVal);
    setActiveJpPattern('custom');
    setJpPerMeeting((prev) => {
      const next = [...prev];
      next[index] = val;
      return next;
    });
  }

  async function handleGenerateRppm(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setRppmError(null);

    if (!selectedChapter) {
      setRppmError(
        `Belum ada data CP & Bab untuk ${rppmSubject} Kelas ${rppmGrade} Semester ${rppmSemester}. Silakan tambahkan data CP terlebih dahulu pada tab Master CP & Daftar Bab.`,
      );
      return;
    }

    const safeStudentCount = Math.max(5, Math.min(50, Math.round(simStudentCount) || 32));
    const sanitizedJpList = jpPerMeeting.slice(0, jumlahPertemuan).map((jp) => clampJp(jp));

    const virtualClassroom: VirtualClassroomInput = {
      grade_level: rppmGrade,
      name: '',
      student_count: safeStudentCount,
      student_profile: {
        interaction_dynamics: {
          dominant_vibe: simVibe,
        },
        readiness_distribution_pct: {
          needs_scaffolding: 25,
          on_track: 55,
          ready_for_challenge: 20,
        },
        special_needs: {
          has_special_needs: false,
          accommodations: [],
        },
      },
    };

    const schoolProfileOverride: SchoolProfileOverrideInput = {
      environment: {
        region_type: 'perkotaan',
        local_context_tags: ['umkm_lokal'],
        local_wisdom_notes: '',
      },
      infrastructure: {
        projector_availability: simProjector,
        internet_in_classroom: simInternet,
        student_device_policy: simDevicePolicy,
      },
      school_culture: {
        jp_duration_minutes: 40,
      },
    };

    const formattedToday = new Intl.DateTimeFormat('id-ID', {
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    }).format(new Date());

    setIsGeneratingRppm(true);
    setRppmAutoFilename(null);
    setRppmHeader(null);
    setRppmMeetings([]);
    setRppmProgressPct(8);
    setRppmProgressText(
      `Tahap 1/2: Menyusun Kerangka Induk RPPM Bab "${selectedChapter.chapterTitle}" (${rppmSubject}, Tanpa Identitas)...`,
    );

    try {
      // TAHAP 1: Kerangka Induk 1 Bab (Mode Anonim)
      const submittedCpText =
        (effectiveRppmCpSelection?.key === selectedChapter.key &&
          effectiveRppmCpSelection.text.trim()) ||
        extractRelevantCpForChapter(
          selectedChapter.cpText,
          selectedChapter.chapterTitle,
        ).formattedFocusedCp ||
        selectedChapter.cpText;

      const headerRes = await generateRppmHeader(sessionToken, {
        anonymous_mode: true,
        subject_area: rppmSubject,
        semester: rppmSemester,
        virtual_classroom: virtualClassroom,
        school_profile_override: schoolProfileOverride,
        cp_text: submittedCpText,
        chapter_title: selectedChapter.chapterTitle,
        topic_title: selectedChapter.chapterTitle,
        jp_per_meeting: sanitizedJpList,
        extra_note: rppmExtraNote.trim(),
        curriculum_edition: selectedEdition,
      });

      const totalJp = sumJpPerMeeting(sanitizedJpList);
      const rincianJpFallback = sanitizedJpList
        .map((jp, idx) => `Pertemuan ${idx + 1}: ${jp} JP (${jp * 40} menit)`)
        .join(', ');

      const anonymousIdentity = {
        ...normalizeIdentitas(headerRes.identitas_terkunci),
        subject_area: headerRes.identitas_terkunci?.subject_area || rppmSubject,
        school_name: '',
        full_name: '',
        nip: '',
        principal_name: '',
        principal_nip: '',
        is_anonymous: true as const,
      };

      const enrichedHeader: GenerateRppmHeaderResponse = {
        ...headerRes,
        identitas_terkunci: anonymousIdentity,
        app_settings: headerRes.app_settings
          ? normalizeAppSettings(headerRes.app_settings)
          : {
              active_semester: rppmSemester,
              academic_year: appSettings.academic_year,
            },
        metadata_bab: {
          kelas: `Kelas ${rppmGrade}`,
          grade_level: rppmGrade,
          rombel: '',
          fase: headerRes.metadata_bab?.fase || 'D',
          jumlah_murid: safeStudentCount,
          bab: headerRes.metadata_bab?.bab || selectedChapter.chapterTitle,
          cp_text:
            headerRes.kerangka_bab?.cp_fokus_bab ||
            headerRes.metadata_bab?.cp_text ||
            submittedCpText,
          total_pertemuan: sanitizedJpList.length,
          total_jp: headerRes.metadata_bab?.total_jp ?? totalJp,
          jp_per_meeting:
            Array.isArray(headerRes.metadata_bab?.jp_per_meeting) &&
            headerRes.metadata_bab.jp_per_meeting.length === sanitizedJpList.length
              ? headerRes.metadata_bab.jp_per_meeting
              : sanitizedJpList,
          alokasi_waktu_ringkas:
            headerRes.metadata_bab?.alokasi_waktu_ringkas ||
            `${totalJp} JP (${sanitizedJpList.length} kali pertemuan)`,
          rincian_jp: headerRes.metadata_bab?.rincian_jp || rincianJpFallback,
          tahun_ajaran:
            headerRes.metadata_bab?.tahun_ajaran || appSettings.academic_year,
          semester: headerRes.metadata_bab?.semester || rppmSemester,
          tanggal_dibuat: headerRes.metadata_bab?.tanggal_dibuat || formattedToday,
        },
        kerangka_bab: headerRes.kerangka_bab ?? {},
        audit_warnings: Array.isArray(headerRes.audit_warnings)
          ? headerRes.audit_warnings
          : [],
      };

      setRppmHeader(enrichedHeader);
      setRppmProgressPct(22);

      // TAHAP 2: Loop berurutan per pertemuan (Mode Anonim)
      const rencanaPertemuan = Array.isArray(enrichedHeader.kerangka_bab?.rencana_pertemuan)
        ? enrichedHeader.kerangka_bab.rencana_pertemuan
        : [];
      const collected: GeneratedMeetingResponse[] = [];
      const prevSummaries: string[] = [];

      for (let idx = 0; idx < sanitizedJpList.length; idx++) {
        const meetingNumber = idx + 1;
        const allocatedJp = sanitizedJpList[idx];
        const planItem = rencanaPertemuan[idx];
        const planTopic = planItem?.topik_pertemuan || selectedChapter.chapterTitle;
        const planTp = planItem?.tujuan_pembelajaran || '';

        setRppmProgressText(
          `Tahap 2/2: Menyusun Pertemuan ${meetingNumber} dari ${sanitizedJpList.length} (${allocatedJp} JP — ${planTopic})...`,
        );
        setRppmProgressPct(
          Math.min(92, Math.round(22 + (idx / sanitizedJpList.length) * 68)),
        );

        const meetingRes = await generateMeetingRppm(sessionToken, {
          anonymous_mode: true,
          subject_area: rppmSubject,
          semester: rppmSemester,
          virtual_classroom: virtualClassroom,
          school_profile_override: schoolProfileOverride,
          cp_text:
            enrichedHeader.kerangka_bab?.cp_fokus_bab ||
            enrichedHeader.metadata_bab.cp_text ||
            submittedCpText,
          chapter_title: selectedChapter.chapterTitle,
          topic_title: planTopic,
          meeting_plan_topic: planTopic,
          meeting_plan_tp: planTp,
          allocated_jp: allocatedJp,
          meeting_number: meetingNumber,
          total_meetings: sanitizedJpList.length,
          previous_meetings_summary: [...prevSummaries],
          extra_note: rppmExtraNote.trim(),
          curriculum_edition: selectedEdition,
        });

        const enrichedMeeting: GeneratedMeetingResponse = {
          ...meetingRes,
          identitas_terkunci: anonymousIdentity,
          metadata_sesi: {
            ...meetingRes.metadata_sesi,
            kelas: `Kelas ${rppmGrade}`,
            jumlah_murid: safeStudentCount,
            allocated_jp: allocatedJp,
            total_minutes: allocatedJp * 40,
            alokasi_waktu:
              meetingRes.metadata_sesi?.alokasi_waktu ||
              `${allocatedJp} JP (${allocatedJp * 40} menit)`,
            bab: meetingRes.metadata_sesi?.bab || selectedChapter.chapterTitle,
            semester: meetingRes.metadata_sesi?.semester || rppmSemester,
            tahun_ajaran:
              meetingRes.metadata_sesi?.tahun_ajaran || appSettings.academic_year,
            pertemuan_ke: meetingNumber,
            total_pertemuan: sanitizedJpList.length,
            tanggal_dibuat: meetingRes.metadata_sesi?.tanggal_dibuat || formattedToday,
          },
        };

        collected.push(enrichedMeeting);
        setRppmMeetings([...collected]);

        const summarySnippet =
          enrichedMeeting.perangkat?.ringkasan_materi_pertemuan ||
          enrichedMeeting.perangkat?.subtopik_pertemuan ||
          planTopic;
        prevSummaries.push(`Pertemuan ${meetingNumber}: ${summarySnippet}`);
      }

      setRppmProgressPct(100);
      setRppmProgressText('Menyusun dokumen Word (.docx) bersih tanpa identitas...');

      try {
        const filename = await downloadFullChapterRppmDocx(enrichedHeader, collected);
        setRppmAutoFilename(filename);
        onNotify(
          'success',
          `RPPM 1 Bab (${rppmSubject}, Tanpa Identitas) selesai disusun! File ${filename} otomatis diunduh.`,
        );
      } catch {
        onNotify(
          'error',
          'RPPM 1 Bab selesai disusun, namun unduhan Word otomatis gagal. Gunakan tombol unduh di bawah.',
        );
      }

      window.setTimeout(() => {
        rppmPreviewRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 150);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      setRppmError(
        err instanceof Error
          ? err.message
          : 'Gagal menyusun RPPM 1 Bab (Mode Admin). Silakan coba kembali.',
      );
    } finally {
      setIsGeneratingRppm(false);
    }
  }

  // =========================================================================
  // HANDLER SUB-MODE B: ANNUAL PLAN (ADMIN — TANPA IDENTITAS)
  // =========================================================================
  const safeAnnualJp = Math.max(1, Math.min(12, Math.round(annualJpPerWeek) || 4));
  const safeAnnualGanjil = Math.max(10, Math.min(22, Math.round(annualWeeksGanjil) || 18));
  const safeAnnualGenap = Math.max(10, Math.min(22, Math.round(annualWeeksGenap) || 16));
  const calcAnnualGanjilJp = safeAnnualJp * safeAnnualGanjil;
  const calcAnnualGenapJp = safeAnnualJp * safeAnnualGenap;
  const calcAnnualTotalJp = calcAnnualGanjilJp + calcAnnualGenapJp;

  async function handleGenerateAnnual(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setAnnualError(null);
    setIsGeneratingAnnual(true);
    setAnnualLoadingStage(0);
    setAnnualAutoFilename(null);

    const formattedToday = new Intl.DateTimeFormat('id-ID', {
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    }).format(new Date());

    try {
      const res = await generateAnnualPlan(sessionToken, {
        anonymous_mode: true,
        subject_area: annualSubject,
        grade_level: annualGrade,
        jp_per_week: safeAnnualJp,
        effective_weeks_ganjil: safeAnnualGanjil,
        effective_weeks_genap: safeAnnualGenap,
        extra_note: annualNote.trim(),
        curriculum_edition: selectedEdition,
      });

      const anonymousIdentity = {
        ...normalizeIdentitas(res.identitas_terkunci),
        subject_area: res.identitas_terkunci?.subject_area || annualSubject,
        school_name: '',
        full_name: '',
        nip: '',
        principal_name: '',
        principal_nip: '',
        is_anonymous: true as const,
      };

      const enriched: GenerateAnnualPlanResponse = {
        ...res,
        identitas_terkunci: anonymousIdentity,
        app_settings: res.app_settings
          ? normalizeAppSettings(res.app_settings)
          : appSettings,
        metadata_tahunan: {
          kelas: res.metadata_tahunan?.kelas || `Kelas ${annualGrade} (Fase D)`,
          grade_level: res.metadata_tahunan?.grade_level ?? annualGrade,
          tahun_ajaran:
            res.metadata_tahunan?.tahun_ajaran || appSettings.academic_year,
          semester_aktif:
            res.metadata_tahunan?.semester_aktif || appSettings.active_semester,
          jp_per_minggu: res.metadata_tahunan?.jp_per_minggu ?? safeAnnualJp,
          pekan_efektif_ganjil:
            res.metadata_tahunan?.pekan_efektif_ganjil ?? safeAnnualGanjil,
          pekan_efektif_genap:
            res.metadata_tahunan?.pekan_efektif_genap ?? safeAnnualGenap,
          total_jp_ganjil: res.metadata_tahunan?.total_jp_ganjil ?? calcAnnualGanjilJp,
          total_jp_genap: res.metadata_tahunan?.total_jp_genap ?? calcAnnualGenapJp,
          total_jp_tahun: res.metadata_tahunan?.total_jp_tahun ?? calcAnnualTotalJp,
          tanggal_dibuat: res.metadata_tahunan?.tanggal_dibuat || formattedToday,
        },
        dokumen: res.dokumen ?? {},
        audit_warnings: Array.isArray(res.audit_warnings) ? res.audit_warnings : [],
      };

      setAnnualResult(enriched);

      try {
        const wordFilename = await downloadAnnualWord(enriched);
        setAnnualAutoFilename(wordFilename);
        onNotify(
          'success',
          `Paket CP–TP–ATP, Prota & Promes (${annualSubject}, Tanpa Identitas) selesai! Word resmi (${wordFilename}) otomatis diunduh.`,
        );
      } catch {
        onNotify(
          'error',
          'Paket administrasi tahunan selesai disusun, tetapi unduhan Word otomatis gagal. Gunakan tombol unduh di bawah.',
        );
      }

      window.setTimeout(() => {
        annualPreviewRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 150);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      setAnnualError(
        err instanceof Error
          ? err.message
          : 'Gagal menyusun paket CP–TP–ATP, Prota & Promes (Mode Admin). Silakan coba kembali.',
      );
    } finally {
      setIsGeneratingAnnual(false);
    }
  }

  return (
    <div className="space-y-6 animate-fade-in">
      {/* Info Banner — Mode Generator Admin (Tanpa Identitas) */}
      <div
        data-testid="admin-generator-banner"
        className="no-print flex items-start gap-3 rounded-2xl border border-indigo-200/90 bg-indigo-50/90 px-5 py-4 text-sm text-indigo-950 shadow-xs"
      >
        <ShieldCheck
          className="mt-0.5 h-5 w-5 shrink-0 text-indigo-700"
          aria-hidden="true"
        />
        <p className="leading-relaxed">
          <strong className="font-semibold">Mode Generator Admin (Tanpa Identitas):</strong>{' '}
          Anda bebas memilih mata pelajaran apa saja tanpa batas kuota. Seluruh hasil dokumen
          Word &amp; Excel otomatis dicetak bersih tanpa nama guru, NIP/NIPPPK, nama kepala
          sekolah, maupun nama sekolah.
        </p>
      </div>

      {/* 3 Sub-Mode Toggle Pills */}
      <div
        role="tablist"
        aria-label="Pilih mode generator perangkat Admin"
        className="glass-panel-subtle no-print grid grid-cols-1 gap-1.5 rounded-2xl p-1.5 lg:inline-grid lg:grid-cols-3"
      >
        <button
          type="button"
          role="tab"
          data-testid="admin-submode-rppm"
          aria-selected={subMode === 'rppm'}
          onClick={() => setSubMode('rppm')}
          className={`inline-flex items-center justify-center gap-2 rounded-xl px-5 py-2.5 text-sm font-semibold transition-all whitespace-nowrap ${
            subMode === 'rppm'
              ? 'bg-indigo-900 text-white shadow-xs'
              : 'text-slate-600 hover:bg-white/70 hover:text-slate-900'
          }`}
        >
          <FileText className="h-4 w-4" aria-hidden="true" />
          <span>Buat RPPM 1 Bab + LKM</span>
        </button>

        <button
          type="button"
          role="tab"
          data-testid="admin-submode-annual"
          aria-selected={subMode === 'annual'}
          onClick={() => setSubMode('annual')}
          className={`inline-flex items-center justify-center gap-2 rounded-xl px-5 py-2.5 text-sm font-semibold transition-all whitespace-nowrap ${
            subMode === 'annual'
              ? 'bg-indigo-900 text-white shadow-xs'
              : 'text-slate-600 hover:bg-white/70 hover:text-slate-900'
          }`}
        >
          <CalendarRange className="h-4 w-4" aria-hidden="true" />
          <span>Buat CP–TP–ATP &amp; Prota/Promes</span>
        </button>

        <button
          type="button"
          role="tab"
          data-testid="admin-submode-assessment"
          aria-selected={subMode === 'assessment'}
          onClick={() => setSubMode('assessment')}
          className={`inline-flex items-center justify-center gap-2 rounded-xl px-5 py-2.5 text-sm font-semibold transition-all whitespace-nowrap ${
            subMode === 'assessment'
              ? 'bg-indigo-900 text-white shadow-xs'
              : 'text-slate-600 hover:bg-white/70 hover:text-slate-900'
          }`}
        >
          <ClipboardCheck className="h-4 w-4" aria-hidden="true" />
          <span>Buat Asesmen &amp; Kisi-Kisi Bab</span>
        </button>
      </div>

      {/* ================================================================= */}
      {/* SUB-MODE A: BUAT RPPM 1 BAB + LKM (ADMIN — BEBAS PILIH MAPEL)     */}
      {/* ================================================================= */}
      {subMode === 'rppm' && (
        <div data-testid="admin-rppm-panel">
          <form
            onSubmit={handleGenerateRppm}
            className="glass-panel no-print rounded-3xl p-5 sm:p-7"
            noValidate
          >
            <div className="mb-6 border-b border-slate-200/80 pb-4">
              <h2 className="text-lg font-bold tracking-tight text-slate-900 sm:text-xl">
                Buat RPPM 1 Bab Utuh + LKM (Mode Tanpa Identitas)
              </h2>
              <p className="mt-1 text-xs text-slate-600 sm:text-sm">
                Pilih mata pelajaran, kelas, semester, dan Bab dari Master CP untuk menghasilkan
                dokumen RPPM Pembelajaran Mendalam yang bersih tanpa identitas pribadi maupun sekolah.
              </p>
            </div>

            {rppmError && (
              <div
                role="alert"
                data-testid="admin-rppm-error"
                className="mb-5 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50/95 px-4 py-3 text-sm text-red-800"
              >
                <AlertCircle
                  className="mt-0.5 h-4 w-4 shrink-0 text-red-600"
                  aria-hidden="true"
                />
                <span>{rppmError}</span>
              </div>
            )}

            <div className="space-y-6">
              {/* Edisi Urutan Bab */}
              <CurriculumEditionToggle
                value={selectedEdition}
                onChange={setSelectedEdition}
                disabled={isGeneratingRppm}
                label="Edisi Urutan Bab"
                helperText="Mengubah edisi langsung memfilter daftar Bab, CP Fokus Bab, dan prediksi JP Bab dari Master CP."
                testId="admin-rppm-edition-toggle"
              />

              {/* 1. Mata Pelajaran + Kelas + Semester */}
              <div className="grid grid-cols-1 gap-4 lg:grid-cols-3">
                <div>
                  <label
                    htmlFor="admin-rppm-subject"
                    className="mb-1.5 block text-sm font-semibold text-slate-800"
                  >
                    1. Mata Pelajaran
                  </label>
                  <select
                    id="admin-rppm-subject"
                    data-testid="admin-rppm-subject"
                    disabled={isGeneratingRppm}
                    value={rppmSubject}
                    onChange={(e) => handleChangeRppmSubject(e.target.value)}
                    className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  >
                    {subjectOptions.map((subject) => (
                      <option key={subject} value={subject}>
                        {subject}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <span className="mb-1.5 block text-sm font-semibold text-slate-800">
                    2. Tingkat Kelas (Fase D)
                  </span>
                  <div
                    role="group"
                    aria-label="Pilih tingkat kelas RPPM"
                    className="grid grid-cols-3 gap-2"
                  >
                    {GRADE_OPTIONS.map((grade) => {
                      const active = rppmGrade === grade;
                      return (
                        <button
                          key={grade}
                          type="button"
                          data-testid={`admin-rppm-grade-${grade}`}
                          disabled={isGeneratingRppm}
                          onClick={() => setRppmGrade(grade)}
                          className={`rounded-xl border px-3 py-2.5 text-sm font-semibold tabular-nums transition-colors ${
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

                <div>
                  <span className="mb-1.5 block text-sm font-semibold text-slate-800">
                    3. Semester
                  </span>
                  <div
                    role="group"
                    aria-label="Pilih semester RPPM"
                    className="grid grid-cols-2 gap-2"
                  >
                    {(['Ganjil', 'Genap'] as const).map((sem) => {
                      const active = rppmSemester === sem;
                      return (
                        <button
                          key={sem}
                          type="button"
                          data-testid={`admin-rppm-semester-${sem.toLowerCase()}`}
                          disabled={isGeneratingRppm}
                          onClick={() => setRppmSemester(sem)}
                          className={`rounded-xl border px-3 py-2.5 text-sm font-semibold transition-colors ${
                            active
                              ? 'border-emerald-700 bg-emerald-700 text-white shadow-xs'
                              : 'border-slate-300/90 bg-white text-slate-700 hover:border-emerald-300 hover:text-emerald-900'
                          }`}
                        >
                          {sem}
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>

              {/* 4. Bab Pembelajaran & Ringkasan CP */}
              <div>
                <label
                  htmlFor="admin-rppm-chapter"
                  className="mb-1.5 block text-sm font-semibold text-slate-800"
                >
                  4. Pilih Bab Pembelajaran
                </label>
                {chapterOptions.length === 0 ? (
                  <div
                    data-testid="admin-rppm-empty-chapters"
                    className="rounded-xl border border-amber-200 bg-amber-50/90 p-4 text-xs leading-relaxed text-amber-950 sm:text-sm"
                  >
                    Belum ada data Master CP &amp; Bab untuk{' '}
                    <strong className="font-semibold">
                      {rppmSubject} Kelas {rppmGrade} Semester {rppmSemester}
                    </strong>
                    . Silakan pilih semester/kelas lain atau tambahkan data CP terlebih dahulu di
                    tab <strong>Master CP &amp; Daftar Bab Semua Mapel</strong>.
                  </div>
                ) : (
                  <>
                    <select
                      id="admin-rppm-chapter"
                      data-testid="admin-rppm-chapter"
                      disabled={isGeneratingRppm}
                      value={selectedChapter?.key ?? ''}
                      onChange={(e) => setSelectedChapterKey(e.target.value)}
                      className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                    >
                      {chapterOptions.map((ch) => (
                        <option key={ch.key} value={ch.key}>
                          {ch.chapterTitle}
                        </option>
                      ))}
                    </select>

                    {selectedChapter && (
                      <CpPreviewBox
                        cpText={selectedChapter.cpText}
                        chapterTitle={selectedChapter.chapterTitle}
                        elemen={selectedChapter.elemen}
                        testId="admin-rppm-cp-box"
                        className="mt-3"
                        onSelectedCpChange={(cp) =>
                          setEffectiveRppmCpSelection({
                            key: selectedChapter.key,
                            text: cp,
                          })
                        }
                      />
                    )}
                  </>
                )}
              </div>

              {/* 5. Pengaturan JP & Pertemuan (Prediksi Otomatis dari Master CP) */}
              <div className="space-y-5 rounded-2xl border border-slate-200/90 bg-white/75 p-4 sm:p-5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <Clock className="h-4 w-4 text-indigo-700" aria-hidden="true" />
                    <h3 className="text-sm font-bold text-slate-900">
                      5. Pengaturan Alokasi JP &amp; Jumlah Pertemuan
                    </h3>
                  </div>
                  <span className="text-xs font-medium text-slate-500">
                    Kelipatan JP/minggu dari Master CP {rppmSubject}
                  </span>
                </div>

                {/* 5a. Alokasi JP per Minggu */}
                <div>
                  <label
                    htmlFor="admin-rppm-jp-week"
                    className="mb-2 block text-xs font-semibold text-slate-700 sm:text-sm"
                  >
                    Alokasi JP per Minggu ({rppmSubject})
                  </label>
                  <div className="flex flex-wrap items-center gap-2">
                    {QUICK_JP_WEEK_OPTIONS.map((jp) => {
                      const active = safeRppmJpPerWeek === jp;
                      return (
                        <button
                          key={jp}
                          type="button"
                          disabled={isGeneratingRppm}
                          onClick={() => setRppmJpPerWeek(jp)}
                          className={`rounded-xl border px-3.5 py-2 text-xs font-semibold tabular-nums transition-colors sm:text-sm ${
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
                        id="admin-rppm-jp-week"
                        data-testid="admin-rppm-jp-week"
                        aria-label="Alokasi JP per minggu RPPM"
                        type="number"
                        min={1}
                        max={12}
                        disabled={isGeneratingRppm}
                        value={rppmJpPerWeek}
                        onChange={(e) => {
                          const val = Number(e.target.value);
                          if (!Number.isNaN(val)) {
                            setRppmJpPerWeek(Math.max(1, Math.min(12, Math.round(val))));
                          }
                        }}
                        className="w-20 rounded-xl border border-slate-300/90 bg-white px-3 py-2 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                      />
                      <span className="text-xs text-slate-500">JP / minggu (1–12)</span>
                    </div>
                  </div>
                </div>

                {/* 5b. Target Total JP Bab */}
                <div className="rounded-xl border border-indigo-200/80 bg-indigo-50/60 p-4">
                  <div className="flex flex-wrap items-start justify-between gap-2">
                    <div className="flex items-start gap-2 text-xs text-indigo-950">
                      <Info className="mt-0.5 h-4 w-4 shrink-0 text-indigo-700" aria-hidden="true" />
                      <div>
                        <p className="font-semibold">
                          Target Total JP Bab (Prediksi Otomatis dari Master CP)
                        </p>
                        <p className="mt-0.5 text-indigo-900/85">
                          Prediksi untuk Bab ini:{' '}
                          <strong className="tabular-nums">
                            {chapterPrediction.total_jp} JP
                          </strong>{' '}
                          ({chapterPrediction.weeks} minggu × {safeRppmJpPerWeek} JP/minggu, dari{' '}
                          {chapterPrediction.total_chapters} Bab pada {chapterPrediction.learning_weeks}{' '}
                          pekan belajar Semester {rppmSemester}).
                        </p>
                      </div>
                    </div>

                    {targetBabJp !== chapterPrediction.total_jp && (
                      <button
                        type="button"
                        disabled={isGeneratingRppm}
                        onClick={() => applyTargetBabJp(chapterPrediction.total_jp)}
                        className="inline-flex items-center gap-1 rounded-lg border border-indigo-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-indigo-900 hover:bg-indigo-100"
                      >
                        <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>Reset ke {chapterPrediction.total_jp} JP</span>
                      </button>
                    )}
                  </div>

                  <div className="mt-3 flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      data-testid="admin-rppm-target-dec"
                      disabled={isGeneratingRppm || targetBabJp <= safeRppmJpPerWeek}
                      onClick={() => applyTargetBabJp(targetBabJp - safeRppmJpPerWeek)}
                      className="inline-flex items-center gap-1 rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-semibold tabular-nums text-slate-800 hover:border-indigo-400 hover:text-indigo-900 disabled:opacity-50"
                    >
                      <Minus className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>{safeRppmJpPerWeek} JP</span>
                    </button>

                    <div className="flex items-center gap-1.5">
                      <input
                        data-testid="admin-rppm-target-input"
                        aria-label="Target Total JP Bab"
                        type="number"
                        min={safeRppmJpPerWeek}
                        max={120}
                        disabled={isGeneratingRppm}
                        value={targetBabJpInput}
                        onChange={(e) => {
                          setTargetBabJpInput(e.target.value);
                          const parsed = Number(e.target.value);
                          if (Number.isFinite(parsed) && parsed >= safeRppmJpPerWeek) {
                            const clamped = Math.min(120, Math.round(parsed));
                            setTargetBabJp(clamped);
                            const rec = computeRecommendedMeetings(clamped, safeRppmJpPerWeek);
                            setJumlahPertemuan(rec);
                            setJpPerMeeting(distributeJpToMeetings(clamped, rec, 'even'));
                            setActiveJpPattern('even');
                          }
                        }}
                        onBlur={() => applyTargetBabJp(Number(targetBabJpInput))}
                        className="w-20 rounded-xl border border-indigo-300 bg-white px-3 py-2 text-center text-sm font-bold tabular-nums text-indigo-950 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                      />
                      <span className="text-xs font-semibold text-indigo-900">JP</span>
                    </div>

                    <button
                      type="button"
                      data-testid="admin-rppm-target-inc"
                      disabled={isGeneratingRppm || targetBabJp >= 120}
                      onClick={() => applyTargetBabJp(targetBabJp + safeRppmJpPerWeek)}
                      className="inline-flex items-center gap-1 rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-semibold tabular-nums text-slate-800 hover:border-indigo-400 hover:text-indigo-900 disabled:opacity-50"
                    >
                      <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>{safeRppmJpPerWeek} JP</span>
                    </button>

                    <div className="flex flex-wrap items-center gap-1.5 pl-1">
                      {QUICK_WEEK_MULTIPLIERS.map((mgg) => {
                        const val = mgg * safeRppmJpPerWeek;
                        const active = targetBabJp === val;
                        return (
                          <button
                            key={mgg}
                            type="button"
                            disabled={isGeneratingRppm}
                            onClick={() => applyTargetBabJp(val)}
                            className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold tabular-nums transition-colors ${
                              active
                                ? 'border-indigo-900 bg-indigo-900 text-white'
                                : 'border-indigo-200 bg-white text-indigo-900 hover:border-indigo-400'
                            }`}
                          >
                            {mgg} mgg ({val} JP)
                          </button>
                        );
                      })}
                    </div>
                  </div>
                </div>

                {/* 5c. Jumlah Pertemuan & Pola JP per Pertemuan */}
                <div className="space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <span className="block text-xs font-semibold text-slate-700 sm:text-sm">
                        Jumlah Pertemuan (1–10)
                      </span>
                      <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                        {QUICK_MEETING_COUNTS.map((cnt) => (
                          <button
                            key={cnt}
                            type="button"
                            data-testid={`admin-rppm-meetings-${cnt}`}
                            disabled={isGeneratingRppm}
                            onClick={() => handleChangeJumlahPertemuan(cnt)}
                            className={`rounded-xl border px-3 py-1.5 text-xs font-semibold tabular-nums transition-colors ${
                              jumlahPertemuan === cnt
                                ? 'border-indigo-900 bg-indigo-900 text-white'
                                : 'border-slate-300 bg-white text-slate-700 hover:border-indigo-300'
                            }`}
                          >
                            {cnt}×
                          </button>
                        ))}
                        <input
                          data-testid="admin-rppm-meetings-input"
                          aria-label="Jumlah pertemuan RPPM"
                          type="number"
                          min={1}
                          max={10}
                          disabled={isGeneratingRppm}
                          value={jumlahPertemuan}
                          onChange={(e) => handleChangeJumlahPertemuan(Number(e.target.value))}
                          className="w-16 rounded-xl border border-slate-300 bg-white px-2.5 py-1.5 text-center text-xs font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                        />
                      </div>
                    </div>

                    <div className="rounded-xl border border-emerald-200 bg-emerald-50/80 px-3.5 py-2 text-right">
                      <p className="text-[11px] font-medium text-emerald-900">
                        Total Terjadwal
                      </p>
                      <p className="text-sm font-bold tabular-nums text-emerald-950">
                        {totalAllocatedJp} JP ({totalAllocatedMinutes} menit)
                      </p>
                      {jpDiffFromTarget !== 0 && (
                        <p className="text-[11px] font-medium text-amber-800">
                          {jpDiffFromTarget > 0 ? `+${jpDiffFromTarget}` : jpDiffFromTarget} JP dari
                          target {targetBabJp} JP
                        </p>
                      )}
                    </div>
                  </div>

                  {/* Quick JP Split Pattern Buttons */}
                  <div className="flex flex-wrap items-center gap-1.5">
                    {[
                      { id: 'even' as const, label: 'Bagi Rata' },
                      { id: '3_2' as const, label: 'Pecah Pola 3+2 JP' },
                      { id: '2_3' as const, label: 'Pecah Pola 2+3 JP' },
                      { id: 'uniform_2' as const, label: 'Seragam 2 JP' },
                      { id: 'uniform_3' as const, label: 'Seragam 3 JP' },
                    ].map((pat) => (
                      <button
                        key={pat.id}
                        type="button"
                        disabled={isGeneratingRppm}
                        onClick={() => handleApplyJpPattern(pat.id)}
                        className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors ${
                          activeJpPattern === pat.id
                            ? 'border-emerald-700 bg-emerald-700 text-white'
                            : 'border-slate-300 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                        }`}
                      >
                        {pat.label}
                      </button>
                    ))}
                  </div>

                  {/* Per-Meeting JP Inputs */}
                  <div className="grid grid-cols-2 gap-2 sm:grid-cols-3 md:grid-cols-5">
                    {jpPerMeeting.slice(0, jumlahPertemuan).map((jp, idx) => (
                      <div
                        key={`admin-mjp-${idx}`}
                        className="flex items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50/80 px-3 py-2"
                      >
                        <label
                          htmlFor={`admin-meeting-jp-${idx}`}
                          className="text-xs font-semibold text-slate-700 whitespace-nowrap"
                        >
                          P.{idx + 1}
                        </label>
                        <div className="flex items-center gap-1">
                          <input
                            id={`admin-meeting-jp-${idx}`}
                            type="number"
                            min={1}
                            max={12}
                            disabled={isGeneratingRppm}
                            value={jp}
                            onChange={(e) =>
                              handleChangeSingleMeetingJp(idx, Number(e.target.value))
                            }
                            className="w-12 rounded-lg border border-slate-300 bg-white px-1.5 py-1 text-center text-xs font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                          />
                          <span className="text-[11px] font-medium text-slate-500">JP</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {/* 6. Accordion Pengaturan Kelas & Sarana Simulasi (Opsional) */}
              <div className="overflow-hidden rounded-2xl border border-slate-200/90 bg-white/80">
                <button
                  type="button"
                  data-testid="admin-sim-accordion-toggle"
                  aria-expanded={simOpen}
                  onClick={() => setSimOpen((prev) => !prev)}
                  className="flex w-full items-center justify-between gap-3 px-4 py-3.5 text-left transition-colors hover:bg-slate-50/90"
                >
                  <div className="flex min-w-0 items-center gap-2.5">
                    <SlidersHorizontal
                      className="h-4 w-4 shrink-0 text-indigo-700"
                      aria-hidden="true"
                    />
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-slate-900">
                        Pengaturan Kelas &amp; Sarana Simulasi{' '}
                        <span className="font-normal text-slate-500">(Opsional)</span>
                      </p>
                      <p className="truncate text-xs text-slate-500">
                        {simStudentCount} murid · {getDominantVibeLabel(simVibe)} · Proyektor{' '}
                        {PROJECTOR_OPTIONS.find((o) => o.value === simProjector)?.label} · Internet{' '}
                        {INTERNET_OPTIONS.find((o) => o.value === simInternet)?.label}
                      </p>
                    </div>
                  </div>
                  {simOpen ? (
                    <ChevronUp className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
                  ) : (
                    <ChevronDown className="h-4 w-4 shrink-0 text-slate-500" aria-hidden="true" />
                  )}
                </button>

                {simOpen && (
                  <div
                    data-testid="admin-sim-accordion-body"
                    className="space-y-4 border-t border-slate-200/80 bg-slate-50/50 p-4 sm:p-5"
                  >
                    <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                      <div>
                        <label
                          htmlFor="admin-sim-students"
                          className="mb-1.5 block text-xs font-semibold text-slate-700"
                        >
                          Jumlah Murid Simulasi
                        </label>
                        <input
                          id="admin-sim-students"
                          data-testid="admin-sim-students"
                          type="number"
                          min={5}
                          max={50}
                          disabled={isGeneratingRppm}
                          value={simStudentCount}
                          onChange={(e) => {
                            const val = Number(e.target.value);
                            if (!Number.isNaN(val)) setSimStudentCount(val);
                          }}
                          className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                        />
                      </div>

                      <div>
                        <label
                          htmlFor="admin-sim-vibe"
                          className="mb-1.5 block text-xs font-semibold text-slate-700"
                        >
                          Dinamika Kelas Murid
                        </label>
                        <select
                          id="admin-sim-vibe"
                          data-testid="admin-sim-vibe"
                          disabled={isGeneratingRppm}
                          value={simVibe}
                          onChange={(e) => setSimVibe(e.target.value as DominantVibe)}
                          className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 focus:border-indigo-700 focus:outline-none"
                        >
                          {DOMINANT_VIBE_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
                      <div>
                        <label
                          htmlFor="admin-sim-projector"
                          className="mb-1.5 block text-xs font-semibold text-slate-700"
                        >
                          Kondisi Proyektor
                        </label>
                        <select
                          id="admin-sim-projector"
                          disabled={isGeneratingRppm}
                          value={simProjector}
                          onChange={(e) =>
                            setSimProjector(e.target.value as ProjectorAvailability)
                          }
                          className="block w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-indigo-700 focus:outline-none sm:text-sm"
                        >
                          {PROJECTOR_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label
                          htmlFor="admin-sim-internet"
                          className="mb-1.5 block text-xs font-semibold text-slate-700"
                        >
                          Internet di Kelas
                        </label>
                        <select
                          id="admin-sim-internet"
                          disabled={isGeneratingRppm}
                          value={simInternet}
                          onChange={(e) =>
                            setSimInternet(e.target.value as InternetInClassroom)
                          }
                          className="block w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-indigo-700 focus:outline-none sm:text-sm"
                        >
                          {INTERNET_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label
                          htmlFor="admin-sim-device"
                          className="mb-1.5 block text-xs font-semibold text-slate-700"
                        >
                          Kebijakan HP Murid
                        </label>
                        <select
                          id="admin-sim-device"
                          disabled={isGeneratingRppm}
                          value={simDevicePolicy}
                          onChange={(e) =>
                            setSimDevicePolicy(e.target.value as StudentDevicePolicy)
                          }
                          className="block w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-indigo-700 focus:outline-none sm:text-sm"
                        >
                          {DEVICE_POLICY_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>

                    <div>
                      <label
                        htmlFor="admin-rppm-note"
                        className="mb-1.5 block text-xs font-semibold text-slate-700"
                      >
                        Catatan / Fokus Tambahan{' '}
                        <span className="font-normal text-slate-500">(Opsional)</span>
                      </label>
                      <textarea
                        id="admin-rppm-note"
                        rows={2}
                        disabled={isGeneratingRppm}
                        value={rppmExtraNote}
                        onChange={(e) => setRppmExtraNote(e.target.value)}
                        placeholder="Misal: Fokuskan studi kasus pada kehidupan sehari-hari murid tanpa perlu menyebutkan nama sekolah tertentu"
                        className="block w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none"
                      />
                    </div>
                  </div>
                )}
              </div>

              {/* Progress Bar */}
              {isGeneratingRppm && (
                <div
                  role="status"
                  aria-live="polite"
                  data-testid="admin-rppm-progress"
                  className="rounded-xl border border-indigo-200 bg-indigo-50/90 p-4"
                >
                  <div className="flex items-center justify-between gap-3 text-xs font-semibold text-indigo-950 sm:text-sm">
                    <span className="flex items-center gap-2">
                      <Loader2 className="h-4 w-4 animate-spin text-indigo-800" aria-hidden="true" />
                      <span>{rppmProgressText}</span>
                    </span>
                    <span className="tabular-nums">{rppmProgressPct}%</span>
                  </div>
                  <div className="mt-2.5 h-2 w-full overflow-hidden rounded-full bg-indigo-200/70">
                    <div
                      className="h-full rounded-full bg-indigo-900 transition-all duration-300"
                      style={{ width: `${rppmProgressPct}%` }}
                    />
                  </div>
                </div>
              )}

              {/* Primary Action */}
              <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200/80 pt-5 sm:flex-row sm:items-center">
                <p className="text-xs text-slate-600">
                  Tanpa batas kuota. Dokumen Word (.docx) dicetak bersih tanpa identitas guru, kepala
                  sekolah, maupun nama sekolah.
                </p>
                <button
                  type="submit"
                  data-testid="admin-rppm-submit"
                  disabled={isGeneratingRppm || !selectedChapter}
                  className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-950/15 transition-all hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
                >
                  {isGeneratingRppm ? (
                    <>
                      <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                      <span>Menyusun RPPM 1 Bab...</span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="h-4 w-4" aria-hidden="true" />
                      <span>Buat RPPM 1 Bab + LKM (Tanpa Identitas)</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </form>

          {/* Preview Area Sub-Mode A */}
          <div ref={rppmPreviewRef} className="scroll-mt-4">
            {rppmMeetings.length > 0 && (
              <MeetingResultPreview
                rppmHeader={rppmHeader}
                meetings={rppmMeetings}
                autoDownloadedFilename={rppmAutoFilename}
                onNotify={onNotify}
              />
            )}
          </div>
        </div>
      )}

      {/* ================================================================= */}
      {/* SUB-MODE B: BUAT CP-TP-ATP & PROTA/PROMES (ADMIN — BEBAS MAPEL)   */}
      {/* ================================================================= */}
      {subMode === 'annual' && (
        <div data-testid="admin-annual-panel">
          <form
            onSubmit={handleGenerateAnnual}
            className="glass-panel no-print rounded-3xl p-5 sm:p-7"
            noValidate
          >
            <div className="mb-6 border-b border-slate-200/80 pb-4">
              <h2 className="text-lg font-bold tracking-tight text-slate-900 sm:text-xl">
                Buat Paket CP–TP–ATP, Prota &amp; Promes (Mode Tanpa Identitas)
              </h2>
              <p className="mt-1 text-xs text-slate-600 sm:text-sm">
                Pilih mata pelajaran apa saja dari Master CP untuk menghasilkan paket administrasi
                tahunan lengkap — siap ekspor Excel Editable (.xlsx), Word Resmi (.docx), dan PDF
                tanpa identitas sekolah maupun tanda tangan.
              </p>
            </div>

            {annualError && (
              <div
                role="alert"
                data-testid="admin-annual-error"
                className="mb-5 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50/95 px-4 py-3 text-sm text-red-800"
              >
                <AlertCircle
                  className="mt-0.5 h-4 w-4 shrink-0 text-red-600"
                  aria-hidden="true"
                />
                <span>{annualError}</span>
              </div>
            )}

            <div className="space-y-6">
              {/* Edisi Urutan Bab */}
              <CurriculumEditionToggle
                value={selectedEdition}
                onChange={setSelectedEdition}
                disabled={isGeneratingAnnual}
                label="Edisi Urutan Bab"
                helperText="Menentukan urutan Bab Ganjil–Genap yang digunakan untuk menyusun CP–TP–ATP, Prota, dan Promes."
                testId="admin-annual-edition-toggle"
              />

              {/* 1. Mata Pelajaran & Tingkat Kelas */}
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                <div>
                  <label
                    htmlFor="admin-annual-subject"
                    className="mb-1.5 block text-sm font-semibold text-slate-800"
                  >
                    1. Mata Pelajaran
                  </label>
                  <select
                    id="admin-annual-subject"
                    data-testid="admin-annual-subject"
                    disabled={isGeneratingAnnual}
                    value={annualSubject}
                    onChange={(e) => handleChangeAnnualSubject(e.target.value)}
                    className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  >
                    {subjectOptions.map((subject) => (
                      <option key={subject} value={subject}>
                        {subject}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <span className="mb-1.5 block text-sm font-semibold text-slate-800">
                    2. Tingkat Kelas (Fase D)
                  </span>
                  <div
                    role="group"
                    aria-label="Pilih tingkat kelas administrasi tahunan"
                    className="grid grid-cols-3 gap-2"
                  >
                    {GRADE_OPTIONS.map((grade) => {
                      const active = annualGrade === grade;
                      return (
                        <button
                          key={grade}
                          type="button"
                          data-testid={`admin-annual-grade-${grade}`}
                          disabled={isGeneratingAnnual}
                          onClick={() => setAnnualGrade(grade)}
                          className={`rounded-xl border px-3 py-2.5 text-sm font-semibold tabular-nums transition-colors ${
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
              </div>

              {/* 3. Alokasi JP per Minggu */}
              <div>
                <label
                  htmlFor="admin-annual-jp-week"
                  className="mb-2 block text-sm font-semibold text-slate-800"
                >
                  3. Alokasi JP per Minggu ({annualSubject})
                </label>
                <div className="flex flex-wrap items-center gap-2">
                  {QUICK_JP_WEEK_OPTIONS.map((jp) => {
                    const active = safeAnnualJp === jp;
                    return (
                      <button
                        key={jp}
                        type="button"
                        disabled={isGeneratingAnnual}
                        onClick={() => setAnnualJpPerWeek(jp)}
                        className={`rounded-xl border px-3.5 py-2 text-xs font-semibold tabular-nums transition-colors sm:text-sm ${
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
                      id="admin-annual-jp-week"
                      data-testid="admin-annual-jp-week"
                      aria-label="Alokasi JP per minggu administrasi tahunan"
                      type="number"
                      min={1}
                      max={12}
                      disabled={isGeneratingAnnual}
                      value={annualJpPerWeek}
                      onChange={(e) => {
                        const val = Number(e.target.value);
                        if (!Number.isNaN(val)) {
                          setAnnualJpPerWeek(Math.max(1, Math.min(12, Math.round(val))));
                        }
                      }}
                      className="w-20 rounded-xl border border-slate-300/90 bg-white px-3 py-2 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                    />
                    <span className="text-xs font-medium text-slate-500">JP / minggu (1–12)</span>
                  </div>
                </div>
              </div>

              {/* 4. Pekan Efektif Ganjil & Genap */}
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                <div>
                  <label
                    htmlFor="admin-annual-weeks-ganjil"
                    className="mb-1.5 block text-sm font-semibold text-slate-800"
                  >
                    4. Pekan Efektif Semester Ganjil
                  </label>
                  <div className="flex items-center gap-2.5">
                    <input
                      id="admin-annual-weeks-ganjil"
                      data-testid="admin-annual-weeks-ganjil"
                      type="number"
                      min={10}
                      max={22}
                      disabled={isGeneratingAnnual}
                      value={annualWeeksGanjil}
                      onChange={(e) => {
                        const val = Number(e.target.value);
                        if (!Number.isNaN(val)) setAnnualWeeksGanjil(val);
                      }}
                      onBlur={() => setAnnualWeeksGanjil(safeAnnualGanjil)}
                      className="w-28 rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                    />
                    <span className="text-xs text-slate-500">pekan efektif (10–22)</span>
                  </div>
                </div>

                <div>
                  <label
                    htmlFor="admin-annual-weeks-genap"
                    className="mb-1.5 block text-sm font-semibold text-slate-800"
                  >
                    5. Pekan Efektif Semester Genap
                  </label>
                  <div className="flex items-center gap-2.5">
                    <input
                      id="admin-annual-weeks-genap"
                      data-testid="admin-annual-weeks-genap"
                      type="number"
                      min={10}
                      max={22}
                      disabled={isGeneratingAnnual}
                      value={annualWeeksGenap}
                      onChange={(e) => {
                        const val = Number(e.target.value);
                        if (!Number.isNaN(val)) setAnnualWeeksGenap(val);
                      }}
                      onBlur={() => setAnnualWeeksGenap(safeAnnualGenap)}
                      className="w-28 rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                    />
                    <span className="text-xs text-slate-500">pekan efektif (10–22)</span>
                  </div>
                </div>
              </div>

              {/* Kotak Kalkulasi Real-time */}
              <div
                data-testid="admin-annual-realtime-calc"
                className="grid grid-cols-1 gap-3 rounded-2xl border border-emerald-200/90 bg-emerald-50/75 p-4 sm:grid-cols-3"
              >
                <div>
                  <p className="text-xs font-medium text-emerald-900">
                    Semester Ganjil ({safeAnnualGanjil} pekan × {safeAnnualJp} JP)
                  </p>
                  <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                    {calcAnnualGanjilJp} JP
                  </p>
                </div>
                <div className="sm:border-l sm:border-emerald-200 sm:pl-4">
                  <p className="text-xs font-medium text-emerald-900">
                    Semester Genap ({safeAnnualGenap} pekan × {safeAnnualJp} JP)
                  </p>
                  <p className="mt-0.5 text-base font-bold tabular-nums text-slate-900">
                    {calcAnnualGenapJp} JP
                  </p>
                </div>
                <div className="sm:border-l sm:border-emerald-200 sm:pl-4">
                  <p className="text-xs font-medium text-emerald-900">
                    Total 1 Tahun Ajaran ({safeAnnualGanjil + safeAnnualGenap} pekan)
                  </p>
                  <p className="mt-0.5 text-base font-bold tabular-nums text-indigo-950">
                    {calcAnnualTotalJp} JP
                  </p>
                </div>
              </div>

              {/* Catatan Kalender Opsional */}
              <div>
                <label
                  htmlFor="admin-annual-note"
                  className="mb-1.5 block text-sm font-semibold text-slate-800"
                >
                  6. Catatan Kalender Pendidikan{' '}
                  <span className="font-normal text-slate-500">(Opsional)</span>
                </label>
                <input
                  id="admin-annual-note"
                  data-testid="admin-annual-note"
                  type="text"
                  disabled={isGeneratingAnnual}
                  value={annualNote}
                  onChange={(e) => setAnnualNote(e.target.value)}
                  placeholder="Misal: MPLS minggu ke-2 Juli, Sumatif Tengah Semester akhir September"
                  className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                />
              </div>

              {/* Loading Indicator */}
              {isGeneratingAnnual && (
                <div
                  role="status"
                  aria-live="polite"
                  data-testid="admin-annual-loading"
                  className="rounded-xl border border-indigo-200 bg-indigo-50/85 p-4"
                >
                  <div className="flex items-center gap-3">
                    <Loader2
                      className="h-5 w-5 shrink-0 animate-spin text-indigo-800"
                      aria-hidden="true"
                    />
                    <div>
                      <p className="text-sm font-semibold text-indigo-950">
                        {ANNUAL_LOADING_STAGES[annualLoadingStage]}
                      </p>
                      <p className="mt-0.5 text-xs text-indigo-800/80">
                        Menyesuaikan alokasi {calcAnnualTotalJp} JP untuk {annualSubject} Kelas{' '}
                        {annualGrade} (Fase D)...
                      </p>
                    </div>
                  </div>
                </div>
              )}

              {/* Primary Submit Button */}
              <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200/80 pt-5 sm:flex-row sm:items-center">
                <p className="text-xs text-slate-600">
                  Tanpa batas kuota. Word Resmi (.docx) dan Excel Editable (.xlsx) dicetak bersih
                  tanpa identitas sekolah, guru, maupun tanda tangan.
                </p>
                <button
                  type="submit"
                  data-testid="admin-annual-submit"
                  disabled={isGeneratingAnnual}
                  className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-950/15 transition-all hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
                >
                  {isGeneratingAnnual ? (
                    <>
                      <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                      <span>Menyusun Paket Tahunan...</span>
                    </>
                  ) : (
                    <>
                      <CalendarRange className="h-4 w-4" aria-hidden="true" />
                      <span>Buat Paket CP–TP–ATP, Prota &amp; Promes (Tanpa Identitas)</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </form>

          {/* Preview Area Sub-Mode B */}
          {annualResult && (
            <AnnualPlanPreview
              annualResult={annualResult}
              autoWordFilename={annualAutoFilename}
              fallbackJpPerWeek={safeAnnualJp}
              fallbackWeeksGanjil={safeAnnualGanjil}
              fallbackWeeksGenap={safeAnnualGenap}
              previewRef={annualPreviewRef}
              onNotify={onNotify}
            />
          )}
        </div>
      )}

      {/* ================================================================= */}
      {/* SUB-MODE C: BUAT ASESMEN & KISI-KISI BAB (ADMIN — TANPA IDENTITAS)*/}
      {/* ================================================================= */}
      {subMode === 'assessment' && (
        <div data-testid="admin-assessment-panel">
          <AssessmentBuilderTab
            mode="admin"
            sessionToken={sessionToken}
            appSettings={appSettings}
            curriculum={curriculum}
            curriculumEdition={selectedEdition}
            onChangeCurriculumEdition={setSelectedEdition}
            onForceLogout={onForceLogout}
            onNotify={onNotify}
          />
        </div>
      )}
    </div>
  );
}
