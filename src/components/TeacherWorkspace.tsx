import { useEffect, useMemo, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  ArrowRight,
  BookOpen,
  Building2,
  CalendarRange,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardCheck,
  Clock,
  FileDown,
  Layers,
  Link2,
  Loader2,
  Lock,
  LogOut,
  MapPin,
  Minus,
  Pencil,
  Plus,
  RefreshCw,
  RotateCcw,
  SlidersHorizontal,
  Users,
} from 'lucide-react';
import type {
  ClassroomPayload,
  CurriculumEdition,
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  SchoolProfile,
  TeacherStoredSession,
  TeacherTab,
} from '../types';
import {
  SessionExpiredError,
  deleteClassroom,
  generateMeetingRppm,
  generateRppmHeader,
  getTeacherCurriculum,
  saveClassroom,
  saveSchoolProfile,
} from '../services/api';
import {
  type JpPatternType,
  applyJpPattern,
  calculateTotalMinutes,
  clampJp,
  computeRecommendedMeetings,
  distributeJpToMeetings,
  findChapterRef,
  flattenChaptersForGrade,
  formatNipDisplay,
  formatSignaturePlaceAndDate,
  formatTodayIndonesian,
  getCurriculumEditionLabel,
  getDominantVibeLabel,
  getSavedJpPerWeek,
  mergeSavedClassroom,
  mergeSchoolProfilePreservingMeta,
  needsTeacherOnboarding,
  normalizeAppSettings,
  normalizeClassroom,
  normalizeCurriculumEdition,
  normalizeCurriculumList,
  normalizeIdentitas,
  normalizeQuota,
  normalizeSchoolProfile,
  predictChapterTargetJP,
  resizeJpPerMeeting,
  sumJpPerMeeting,
  toDisplayList,
  toDisplayText,
} from '../utils/helpers';
import { downloadFullChapterRppmDocx } from '../utils/DocxBuilder';
import { AnnualPlanTab } from './AnnualPlanTab';
import { AssessmentBuilderTab } from './AssessmentBuilderTab';
import { ClassroomsTab } from './ClassroomsTab';
import { CurriculumEditionToggle } from './CurriculumEditionToggle';
import { extractRelevantCpForChapter } from '../utils/cpClauseFilter';
import { CpPreviewBox } from './CpPreviewBox';
import { SchoolProfileTab } from './SchoolProfileTab';
import { MeetingResultPreview } from './MeetingResultPreview';
import {
  TeacherSetupModal,
  type TeacherPrintSettingsInput,
} from './TeacherSetupModal';
import workspaceBannerBg from '../assets/images/langit_belajar_workspace_banner_1798043672151.jpg';

interface TeacherWorkspaceProps {
  session: TeacherStoredSession;
  onUpdateSession: (updater: (prev: TeacherStoredSession) => TeacherStoredSession) => void;
  onForceLogout: (message: string) => void;
  onLogout: () => void;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

const QUICK_MEETINGS = [1, 2, 3, 4, 5, 6];
const QUICK_WEEK_MULTIPLES = [1, 2, 3, 4, 5, 6];

export function TeacherWorkspace({
  session,
  onUpdateSession,
  onForceLogout,
  onLogout,
  onNotify,
}: TeacherWorkspaceProps) {
  const isOnboardingRequired = needsTeacherOnboarding(session.school_profile);
  const savedJpPerWeek = getSavedJpPerWeek(session.school_profile);
  const curriculumEdition: CurriculumEdition = normalizeCurriculumEdition(
    session.curriculum_edition ?? session.school_profile.curriculum_edition,
  );
  const jpPerWeek = Math.max(1, savedJpPerWeek);
  const maxTargetBabJp = Math.max(60, jpPerWeek * 12);
  const [isSetupModalManualOpen, setIsSetupModalManualOpen] = useState(false);
  const [setupModalFocus, setSetupModalFocus] = useState<'jp' | 'print'>('jp');
  const [isSwitchingEdition, setIsSwitchingEdition] = useState(false);
  const showSetupModal = isOnboardingRequired || isSetupModalManualOpen;
  const signaturePlaceDateDisplay = formatSignaturePlaceAndDate(session.school_profile);
  const hasCustomPrintSettings = Boolean(
    session.school_profile.print_city || session.school_profile.print_date,
  );

  const [activeTab, setActiveTab] = useState<TeacherTab>('generate');

  // Form states for Tab 1: 1 Bab Utuh Deep Learning RPPM + LKM
  const [classroomId, setClassroomId] = useState<string>(
    session.classrooms[0]?.id ?? '',
  );
  const [selectedChapterKey, setSelectedChapterKey] = useState<string>('');
  const [targetBabJp, setTargetBabJp] = useState<number>(jpPerWeek);
  const [targetBabJpInput, setTargetBabJpInput] = useState<string>(String(jpPerWeek));
  const [totalMeetings, setTotalMeetings] = useState<number>(1);
  const [jpPerMeeting, setJpPerMeeting] = useState<number[]>([jpPerWeek]);
  const [activePattern, setActivePattern] = useState<JpPatternType>('custom');
  const [useAtpTpRef, setUseAtpTpRef] = useState<boolean>(true);
  const [isTpListExpanded, setIsTpListExpanded] = useState<boolean>(false);
  const [topicFocus, setTopicFocus] = useState<string>('');
  const [effectiveCpSelection, setEffectiveCpSelection] = useState<{
    key: string;
    text: string;
  } | null>(null);
  const [isRefreshingCurriculum, setIsRefreshingCurriculum] = useState(false);

  // 2-stage generation state (Stage 1: Header 1 Bab -> Stage 2: Loop Pertemuan 1..N)
  const [isGenerating, setIsGenerating] = useState(false);
  const [generationStage, setGenerationStage] = useState<'idle' | 'header' | 'meeting'>(
    'idle',
  );
  const [currentMeetingStep, setCurrentMeetingStep] = useState(0);
  const [currentMeetingJp, setCurrentMeetingJp] = useState(2);
  const [targetMeetingsCount, setTargetMeetingsCount] = useState(1);
  const [formError, setFormError] = useState<string | null>(null);
  const [rppmHeader, setRppmHeader] = useState<GenerateRppmHeaderResponse | null>(null);
  const [generatedMeetings, setGeneratedMeetings] = useState<
    GeneratedMeetingResponse[]
  >([]);
  const [autoDownloadedFilename, setAutoDownloadedFilename] = useState<
    string | null
  >(null);
  const previewRef = useRef<HTMLDivElement | null>(null);
  const baseRppmDateRef = useRef<string>('');
  const lastAppliedRefSignature = useRef<string>('');

  useEffect(() => {
    if (session.classrooms.length === 0) {
      setClassroomId('');
    } else if (!session.classrooms.some((c) => c.id === classroomId)) {
      setClassroomId(session.classrooms[0].id);
    }
  }, [session.classrooms, classroomId]);

  const selectedClassroom =
    session.classrooms.find((c) => c.id === classroomId) ?? null;

  const chapterOptions = useMemo(
    () =>
      flattenChaptersForGrade(
        session.curriculum,
        selectedClassroom?.grade_level ?? null,
        session.app_settings.active_semester,
      ),
    [
      session.curriculum,
      selectedClassroom?.grade_level,
      session.app_settings.active_semester,
    ],
  );

  // Keep selected chapter synchronized when classroom or curriculum changes
  useEffect(() => {
    if (chapterOptions.length === 0) {
      setSelectedChapterKey('');
      return;
    }
    if (!chapterOptions.some((opt) => opt.key === selectedChapterKey)) {
      setSelectedChapterKey(chapterOptions[0].key);
    }
  }, [chapterOptions, selectedChapterKey]);

  const selectedChapter =
    chapterOptions.find((opt) => opt.key === selectedChapterKey) ??
    chapterOptions[0] ??
    null;

  const matchedChapterRef = useMemo(
    () =>
      selectedClassroom && selectedChapter
        ? findChapterRef(
            selectedClassroom.grade_level,
            selectedChapter.chapterTitle,
            session.school_profile,
          )
        : null,
    [selectedClassroom, selectedChapter, session.school_profile],
  );

  const chapterPrediction = useMemo(
    () =>
      selectedClassroom && selectedChapter
        ? predictChapterTargetJP(
            selectedClassroom.grade_level,
            selectedChapter.chapterTitle,
            session.curriculum,
            session.app_settings.active_semester,
            jpPerWeek,
          )
        : null,
    [
      selectedClassroom,
      selectedChapter,
      session.curriculum,
      session.app_settings.active_semester,
      jpPerWeek,
    ],
  );

  const hasValidAtpRef = Boolean(matchedChapterRef && matchedChapterRef.total_jp > 0);

  const recommendedJP = hasValidAtpRef
    ? Math.max(jpPerWeek, Math.round(Number(matchedChapterRef!.total_jp)))
    : chapterPrediction
      ? chapterPrediction.total_jp
      : jpPerWeek;

  const recommendationSourceLabel = hasValidAtpRef
    ? `Rujukan CP–TP–ATP (TA ${matchedChapterRef!.tahun_ajaran})`
    : chapterPrediction
      ? `Prediksi otomatis dari Master CP & Bab (${chapterPrediction.weeks} pekan × ${jpPerWeek} JP/minggu dari ${chapterPrediction.total_chapters} Bab di Semester ${session.app_settings.active_semester})`
      : '';

  const recommendedMeetings = computeRecommendedMeetings(recommendedJP, jpPerWeek);

  // Auto-populate Target Total JP Bab, Jumlah Pertemuan, and JP per Pertemuan when Rombel, Bab, ATP ref, Master CP, or jpPerWeek changes
  useEffect(() => {
    if (!selectedClassroom || !selectedChapter) return;
    const signature = [
      selectedClassroom.grade_level,
      selectedChapter.key,
      session.app_settings.active_semester,
      jpPerWeek,
      hasValidAtpRef ? 'atp' : 'prediksi_master',
      recommendedJP,
      matchedChapterRef?.tahun_ajaran ?? '',
    ].join('::');

    if (lastAppliedRefSignature.current === signature) {
      return;
    }
    lastAppliedRefSignature.current = signature;

    const clampedRec = Math.max(jpPerWeek, Math.min(maxTargetBabJp, recommendedJP));
    const recMeetings = computeRecommendedMeetings(clampedRec, jpPerWeek);
    setTargetBabJp(clampedRec);
    setTargetBabJpInput(String(clampedRec));
    setTotalMeetings(recMeetings);
    setActivePattern('even');
    setJpPerMeeting(distributeJpToMeetings(clampedRec, recMeetings));
    if (hasValidAtpRef) {
      setUseAtpTpRef(true);
    }
    setIsTpListExpanded(false);
  }, [
    selectedClassroom,
    selectedChapter,
    session.app_settings.active_semester,
    jpPerWeek,
    maxTargetBabJp,
    hasValidAtpRef,
    recommendedJP,
    matchedChapterRef?.tahun_ajaran,
  ]);

  const jpDuration = session.school_profile.school_culture.jp_duration_minutes || 40;
  const totalJpAll = sumJpPerMeeting(jpPerMeeting);
  const totalMinutesAll = calculateTotalMinutes(totalJpAll, jpDuration);
  const safeTargetBabJp = Math.max(
    jpPerWeek,
    Math.min(maxTargetBabJp, Math.round(targetBabJp) || jpPerWeek),
  );
  const jpDiffFromTarget = totalJpAll - safeTargetBabJp;

  const isDeviatedFromRecommendation = Boolean(
    selectedChapter &&
      (safeTargetBabJp !== recommendedJP ||
        totalMeetings !== recommendedMeetings ||
        totalJpAll !== recommendedJP),
  );

  const quotaPct =
    session.quota.limit > 0
      ? Math.max(0, Math.min(100, (session.quota.remaining / session.quota.limit) * 100))
      : 0;

  function applyTargetBabJpAndSync(nextRawJp: number) {
    const clamped = Math.max(
      jpPerWeek,
      Math.min(maxTargetBabJp, Math.round(nextRawJp) || jpPerWeek),
    );
    const nextMeetings = computeRecommendedMeetings(clamped, jpPerWeek);
    setTargetBabJp(clamped);
    setTargetBabJpInput(String(clamped));
    setTotalMeetings(nextMeetings);
    setActivePattern('even');
    setJpPerMeeting(distributeJpToMeetings(clamped, nextMeetings));
  }

  function handleTargetBabJpInputChange(rawStr: string) {
    setTargetBabJpInput(rawStr);
    if (rawStr.trim() === '') return;
    const parsed = Number(rawStr);
    if (Number.isFinite(parsed) && parsed >= 1) {
      const rounded = Math.round(parsed);
      if (rounded >= jpPerWeek && rounded <= maxTargetBabJp) {
        setTargetBabJp(rounded);
      }
    }
  }

  function handleTargetBabJpInputBlur() {
    const parsed = Number(targetBabJpInput);
    const clamped =
      targetBabJpInput.trim() === '' || !Number.isFinite(parsed)
        ? jpPerWeek
        : Math.max(jpPerWeek, Math.min(maxTargetBabJp, Math.round(parsed)));
    setTargetBabJp(clamped);
    setTargetBabJpInput(String(clamped));
  }

  function handleAutoSyncMeetingsFromTarget() {
    const parsed = Number(targetBabJpInput);
    const clamped =
      targetBabJpInput.trim() === '' || !Number.isFinite(parsed)
        ? safeTargetBabJp
        : Math.max(jpPerWeek, Math.min(maxTargetBabJp, Math.round(parsed)));
    applyTargetBabJpAndSync(clamped);
  }

  function handleResetToRecommendation() {
    applyTargetBabJpAndSync(recommendedJP);
  }

  function handleTotalMeetingsChange(nextCount: number) {
    const safeNext = Math.max(1, Math.min(10, Math.round(nextCount) || 1));
    setTotalMeetings(safeNext);
    if (safeTargetBabJp > 0) {
      setActivePattern('even');
      setJpPerMeeting(distributeJpToMeetings(safeTargetBabJp, safeNext));
    } else {
      setJpPerMeeting((prev) => resizeJpPerMeeting(prev, safeNext, activePattern));
    }
  }

  function handleApplyEvenTarget() {
    setActivePattern('even');
    setJpPerMeeting(distributeJpToMeetings(safeTargetBabJp, totalMeetings));
  }

  function handleApplyAlternatingPattern(pattern: '3+2' | '2+3') {
    const patternKey = pattern === '3+2' ? '3_2' : '2_3';
    setActivePattern(patternKey);
    if (safeTargetBabJp >= 5) {
      const nextDistribution = distributeJpToMeetings(safeTargetBabJp, undefined, pattern);
      setTotalMeetings(nextDistribution.length);
      setJpPerMeeting(nextDistribution);
    } else {
      setJpPerMeeting(applyJpPattern(totalMeetings, patternKey));
    }
  }

  function handleApplyUniformPattern(pattern: 'uniform_2' | 'uniform_3') {
    setActivePattern(pattern);
    setJpPerMeeting(applyJpPattern(totalMeetings, pattern));
  }

  function handleUpdateMeetingJp(meetingIndex: number, rawValue: number) {
    const safeJp = clampJp(rawValue);
    setActivePattern('custom');
    setJpPerMeeting((prev) =>
      prev.map((val, idx) => (idx === meetingIndex ? safeJp : val)),
    );
  }

  async function handleSwitchCurriculumEdition(nextEdition: CurriculumEdition) {
    if (nextEdition === curriculumEdition || isSwitchingEdition || isGenerating) {
      return;
    }

    const updatedProfile = mergeSchoolProfilePreservingMeta(session.school_profile, {
      curriculum_edition: nextEdition,
    });

    // Update edition immediately so all 3 tabs stay synchronized
    onUpdateSession((prev) => ({
      ...prev,
      curriculum_edition: nextEdition,
      school_profile: mergeSchoolProfilePreservingMeta(prev.school_profile, {
        curriculum_edition: nextEdition,
      }),
    }));

    setIsSwitchingEdition(true);
    try {
      const res = await getTeacherCurriculum(session.session_token, nextEdition);
      const nextCurriculum = normalizeCurriculumList(res.curriculum);
      const resolvedEdition = normalizeCurriculumEdition(
        res.curriculum_edition ?? nextEdition,
      );
      onUpdateSession((prev) => ({
        ...prev,
        curriculum_edition: resolvedEdition,
        curriculum: nextCurriculum,
        app_settings: res.app_settings
          ? normalizeAppSettings(res.app_settings)
          : prev.app_settings,
      }));
      onNotify(
        'success',
        `Daftar Bab diperbarui ke edisi ${getCurriculumEditionLabel(resolvedEdition)}.`,
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error
          ? err.message
          : 'Gagal memuat daftar Bab untuk edisi kurikulum tersebut.',
      );
    } finally {
      setIsSwitchingEdition(false);
    }

    // Persist edition preference in background so it syncs across devices
    void saveSchoolProfile(session.session_token, updatedProfile).catch((syncErr) => {
      if (syncErr instanceof SessionExpiredError) {
        onForceLogout(syncErr.message);
      }
    });
  }

  async function handleReloadCurriculum() {
    setIsRefreshingCurriculum(true);
    try {
      const res = await getTeacherCurriculum(session.session_token, curriculumEdition);
      const nextCurriculum = normalizeCurriculumList(res.curriculum);
      onUpdateSession((prev) => ({
        ...prev,
        curriculum: nextCurriculum,
        app_settings: res.app_settings
          ? normalizeAppSettings(res.app_settings)
          : prev.app_settings,
      }));
      onNotify(
        'success',
        `Data Bab dan CP terbaru (${getCurriculumEditionLabel(curriculumEdition)}) berhasil dimuat ulang.`,
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error ? err.message : 'Gagal memuat ulang data Bab.',
      );
    } finally {
      setIsRefreshingCurriculum(false);
    }
  }

  async function handleSaveOnboardingJp(
    nextJpPerWeek: number,
    selectedEdition: CurriculumEdition,
    printSettings: TeacherPrintSettingsInput,
  ) {
    const updatedProfile = mergeSchoolProfilePreservingMeta(session.school_profile, {
      default_jp_per_week: nextJpPerWeek,
      onboarding_confirmed: true,
      curriculum_edition: selectedEdition,
      print_city: printSettings.printCity,
      print_date: printSettings.printDate,
    });
    try {
      const res = await saveSchoolProfile(session.session_token, updatedProfile);
      const saved = mergeSchoolProfilePreservingMeta(
        mergeSchoolProfilePreservingMeta(
          updatedProfile,
          res.school_profile ? normalizeSchoolProfile(res.school_profile) : {},
        ),
        {
          curriculum_edition: selectedEdition,
          print_city: printSettings.printCity,
          print_date: printSettings.printDate,
        },
      );

      // Refresh curriculum list for the chosen edition
      let refreshedCurriculum = session.curriculum;
      let refreshedSettings = session.app_settings;
      try {
        const curRes = await getTeacherCurriculum(
          session.session_token,
          selectedEdition,
        );
        refreshedCurriculum = normalizeCurriculumList(curRes.curriculum);
        if (curRes.app_settings) {
          refreshedSettings = normalizeAppSettings(curRes.app_settings);
        }
      } catch (curErr) {
        if (curErr instanceof SessionExpiredError) {
          onForceLogout(curErr.message);
          return;
        }
      }

      onUpdateSession((prev) => ({
        ...prev,
        curriculum_edition: selectedEdition,
        school_profile: saved,
        curriculum: refreshedCurriculum,
        app_settings: refreshedSettings,
      }));
      setIsSetupModalManualOpen(false);
      const savedSignatureLine = formatSignaturePlaceAndDate(saved);
      onNotify(
        'success',
        `Pengaturan ${nextJpPerWeek} JP/minggu, edisi ${getCurriculumEditionLabel(selectedEdition)}, dan tanda tangan (${savedSignatureLine}) berhasil disimpan.`,
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      throw err;
    }
  }

  async function handleSaveSchoolProfile(profile: SchoolProfile) {
    const payloadToSave = mergeSchoolProfilePreservingMeta(
      session.school_profile,
      profile,
    );
    try {
      const res = await saveSchoolProfile(session.session_token, payloadToSave);
      const saved = mergeSchoolProfilePreservingMeta(
        mergeSchoolProfilePreservingMeta(
          payloadToSave,
          res.school_profile ? normalizeSchoolProfile(res.school_profile) : {},
        ),
        {
          print_city: profile.print_city ?? '',
          print_date: profile.print_date ?? '',
        },
      );
      onUpdateSession((prev) => ({
        ...prev,
        school_profile: saved,
      }));
      onNotify(
        'success',
        'Kondisi sarana, lingkungan belajar, serta tempat & tanggal cetak berhasil disimpan.',
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      throw err;
    }
  }

  async function handleSaveClassroom(payload: ClassroomPayload) {
    try {
      const res = await saveClassroom(session.session_token, payload);
      onUpdateSession((prev) => ({
        ...prev,
        classrooms: mergeSavedClassroom(prev.classrooms, payload, res),
      }));
      onNotify(
        'success',
        payload.id
          ? `Profil rombel ${payload.name} berhasil diperbarui.`
          : `Rombel ${payload.name} berhasil ditambahkan.`,
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      throw err;
    }
  }

  async function handleDeleteClassroom(targetId: string) {
    try {
      const res = await deleteClassroom(session.session_token, targetId);
      onUpdateSession((prev) => ({
        ...prev,
        classrooms: Array.isArray(res.classrooms)
          ? res.classrooms.map((c) => normalizeClassroom(c))
          : prev.classrooms.filter((c) => c.id !== targetId),
      }));
      onNotify('success', 'Profil rombel berhasil dihapus.');
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error ? err.message : 'Gagal menghapus rombel.',
      );
    }
  }

  async function handleGenerateSequence(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setFormError(null);

    if (!selectedClassroom) {
      setFormError('Pilih rombel terlebih dahulu.');
      return;
    }
    if (!selectedChapter) {
      setFormError(
        `Daftar Bab untuk Kelas ${selectedClassroom.grade_level} pada Semester ${session.app_settings.active_semester} belum tersedia. Hubungi Admin atau klik Muat Ulang Data Bab.`,
      );
      return;
    }

    const safeTotalMeetings = Math.max(1, Math.min(10, Math.round(totalMeetings) || 1));

    // Pre-flight quota check without hitting server
    if (session.quota.remaining < safeTotalMeetings) {
      setFormError(
        `Sisa kuota Anda saat ini (${session.quota.remaining}) tidak mencukupi untuk membuat ${safeTotalMeetings} pertemuan. Kurangi jumlah pertemuan atau hubungi Admin untuk reset kuota.`,
      );
      return;
    }

    const normalizedJpList = Array.from({ length: safeTotalMeetings }, (_, idx) =>
      clampJp(Number(jpPerMeeting[idx]) || 2),
    );
    const totalJpPlanned = sumJpPerMeeting(normalizedJpList);
    const formattedToday = formatTodayIndonesian();

    // Combine manual topic focus with ATP TP list when checkbox is checked
    const baseNote = topicFocus.trim();
    const effectiveExtraNote =
      matchedChapterRef && useAtpTpRef && matchedChapterRef.tp_list.length > 0
        ? [
            baseNote,
            `Acuan Rumusan TP dari ATP:\n${matchedChapterRef.tp_list
              .map((tp, idx) => `${idx + 1}. ${tp}`)
              .join('\n')}`,
          ]
            .filter(Boolean)
            .join('\n\n')
        : baseNote;

    setIsGenerating(true);
    setGenerationStage('header');
    setTargetMeetingsCount(safeTotalMeetings);
    setCurrentMeetingStep(0);
    setCurrentMeetingJp(normalizedJpList[0] ?? 2);
    setRppmHeader(null);
    setGeneratedMeetings([]);
    setAutoDownloadedFilename(null);

    const collected: GeneratedMeetingResponse[] = [];
    const previousSummaries: string[] = [];

    try {
      // =================================================================
      // TAHAP 1 — Buat Kerangka Induk RPPM 1 Bab Utuh
      // =================================================================
      const submittedCpText =
        (effectiveCpSelection?.key === selectedChapter.key &&
          effectiveCpSelection.text.trim()) ||
        extractRelevantCpForChapter(
          selectedChapter.cpText,
          selectedChapter.chapterTitle,
        ).formattedFocusedCp ||
        selectedChapter.cpText;

      const headerRes = await generateRppmHeader(session.session_token, {
        classroom_id: selectedClassroom.id,
        cp_text: submittedCpText,
        chapter_title: selectedChapter.chapterTitle,
        topic_title: baseNote,
        jp_per_meeting: normalizedJpList,
        extra_note: effectiveExtraNote,
        curriculum_edition: curriculumEdition,
      });

      const rincianJpFallback = normalizedJpList
        .map(
          (jp, idx) =>
            `Pertemuan ${idx + 1}: ${jp} JP (${calculateTotalMinutes(jp, jpDuration)} menit)`,
        )
        .join(', ');

      const rawBaseDate = headerRes.metadata_bab?.tanggal_dibuat || formattedToday;
      baseRppmDateRef.current = rawBaseDate;
      const resolvedSignatureDate = formatSignaturePlaceAndDate(
        session.school_profile,
        rawBaseDate,
      );

      const enrichedHeader: GenerateRppmHeaderResponse = {
        ...headerRes,
        identitas_terkunci: normalizeIdentitas(
          headerRes.identitas_terkunci ?? session.identitas_terkunci,
        ),
        app_settings: headerRes.app_settings
          ? normalizeAppSettings(headerRes.app_settings)
          : session.app_settings,
        metadata_bab: {
          kelas: headerRes.metadata_bab?.kelas || selectedClassroom.name,
          grade_level:
            headerRes.metadata_bab?.grade_level ?? selectedClassroom.grade_level,
          rombel: headerRes.metadata_bab?.rombel || selectedClassroom.name,
          fase: headerRes.metadata_bab?.fase || 'D',
          jumlah_murid:
            headerRes.metadata_bab?.jumlah_murid ?? selectedClassroom.student_count,
          bab: headerRes.metadata_bab?.bab || selectedChapter.chapterTitle,
          cp_text:
            headerRes.kerangka_bab?.cp_fokus_bab ||
            headerRes.metadata_bab?.cp_text ||
            submittedCpText,
          total_pertemuan:
            headerRes.metadata_bab?.total_pertemuan ?? safeTotalMeetings,
          total_jp: headerRes.metadata_bab?.total_jp ?? totalJpPlanned,
          jp_per_meeting:
            Array.isArray(headerRes.metadata_bab?.jp_per_meeting) &&
            headerRes.metadata_bab.jp_per_meeting.length > 0
              ? headerRes.metadata_bab.jp_per_meeting
              : normalizedJpList,
          alokasi_waktu_ringkas:
            headerRes.metadata_bab?.alokasi_waktu_ringkas ||
            `${totalJpPlanned} JP (${safeTotalMeetings} kali pertemuan)`,
          rincian_jp: headerRes.metadata_bab?.rincian_jp || rincianJpFallback,
          tahun_ajaran:
            headerRes.metadata_bab?.tahun_ajaran || session.app_settings.academic_year,
          semester:
            headerRes.metadata_bab?.semester || session.app_settings.active_semester,
          tanggal_dibuat: resolvedSignatureDate,
        },
        kerangka_bab: headerRes.kerangka_bab ?? {},
        audit_warnings: Array.isArray(headerRes.audit_warnings)
          ? headerRes.audit_warnings
          : [],
      };

      setRppmHeader(enrichedHeader);
      const rencanaPertemuan = Array.isArray(
        enrichedHeader.kerangka_bab?.rencana_pertemuan,
      )
        ? enrichedHeader.kerangka_bab.rencana_pertemuan
        : [];

      // =================================================================
      // TAHAP 2 — Loop Susun Langkah Pembelajaran & LKM Pertemuan 1..N
      // =================================================================
      setGenerationStage('meeting');

      for (let i = 1; i <= safeTotalMeetings; i++) {
        const plan = rencanaPertemuan[i - 1];
        const currentJP = normalizedJpList[i - 1] ?? 2;
        const currentMinutes = calculateTotalMinutes(currentJP, jpDuration);
        setCurrentMeetingStep(i);
        setCurrentMeetingJp(currentJP);

        const res = await generateMeetingRppm(session.session_token, {
          classroom_id: selectedClassroom.id,
          cp_text:
            enrichedHeader.kerangka_bab?.cp_fokus_bab ||
            enrichedHeader.metadata_bab.cp_text ||
            submittedCpText,
          chapter_title: selectedChapter.chapterTitle,
          topic_title: baseNote,
          meeting_plan_topic: plan?.topik_pertemuan || '',
          meeting_plan_tp: plan?.tujuan_pembelajaran || '',
          allocated_jp: currentJP,
          meeting_number: i,
          total_meetings: safeTotalMeetings,
          previous_meetings_summary: [...previousSummaries],
          extra_note: effectiveExtraNote,
          curriculum_edition: curriculumEdition,
        });

        const enrichedMeeting: GeneratedMeetingResponse = {
          ...res,
          identitas_terkunci: normalizeIdentitas(
            res.identitas_terkunci ?? enrichedHeader.identitas_terkunci,
          ),
          metadata_sesi: {
            kelas: res.metadata_sesi?.kelas || selectedClassroom.name,
            jumlah_murid:
              res.metadata_sesi?.jumlah_murid ?? selectedClassroom.student_count,
            allocated_jp: res.metadata_sesi?.allocated_jp ?? currentJP,
            total_minutes: res.metadata_sesi?.total_minutes ?? currentMinutes,
            alokasi_waktu:
              res.metadata_sesi?.alokasi_waktu ||
              `${currentJP} JP (${currentMinutes} menit)`,
            tanggal_dibuat: formatSignaturePlaceAndDate(
              session.school_profile,
              res.metadata_sesi?.tanggal_dibuat || rawBaseDate,
            ),
            tahun_ajaran:
              res.metadata_sesi?.tahun_ajaran || session.app_settings.academic_year,
            semester:
              res.metadata_sesi?.semester || session.app_settings.active_semester,
            bab: res.metadata_sesi?.bab || selectedChapter.chapterTitle,
            pertemuan_ke: res.metadata_sesi?.pertemuan_ke ?? i,
            total_pertemuan: res.metadata_sesi?.total_pertemuan ?? safeTotalMeetings,
          },
        };

        collected.push(enrichedMeeting);
        setGeneratedMeetings([...collected]);

        const subtopik =
          toDisplayText(res.perangkat?.subtopik_pertemuan, '') ||
          toDisplayText(plan?.topik_pertemuan, '') ||
          toDisplayText(res.perangkat?.judul_perangkat, '') ||
          selectedChapter.chapterTitle;
        const ringkasan =
          toDisplayText(res.perangkat?.ringkasan_materi_pertemuan, '') ||
          toDisplayList(res.perangkat?.tujuan_pembelajaran).join('; ') ||
          subtopik;
        previousSummaries.push(`Pertemuan ${i} (${subtopik}): ${ringkasan}`);

        // Update remaining quota immediately after each meeting completes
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
        }));
      }

      // Auto-download 1 full-chapter Word (.docx) once all 1..N finish
      try {
        const filename = await downloadFullChapterRppmDocx(enrichedHeader, collected);
        setAutoDownloadedFilename(filename);
        onNotify(
          'success',
          `Selesai! RPPM 1 Bab Utuh (${collected.length} pertemuan) & semua LKM otomatis diunduh (${filename}).`,
        );
      } catch {
        onNotify(
          'error',
          'RPPM 1 Bab selesai dibuat, tetapi unduhan otomatis gagal. Gunakan tombol unduh di bawah.',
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
      const msg =
        err instanceof Error
          ? err.message
          : 'Gagal menyusun perangkat RPPM. Silakan coba kembali.';
      setFormError(
        collected.length > 0
          ? `Berhenti pada Pertemuan ${collected.length + 1}: ${msg}. Hasil ${collected.length} pertemuan sebelumnya tetap tersedia di bawah.`
          : msg,
      );
    } finally {
      setIsGenerating(false);
      setGenerationStage('idle');
    }
  }

  const totalStages = targetMeetingsCount + 1;
  const completedWeight =
    generationStage === 'header'
      ? 1
      : generationStage === 'meeting'
        ? Math.min(totalStages, currentMeetingStep + 1)
        : 0;
  const progressPct =
    totalStages > 0 ? Math.round((completedWeight / totalStages) * 100) : 0;

  // Live-synced signature place & date so changing print settings immediately updates preview & exports
  const liveRppmSignatureDate = formatSignaturePlaceAndDate(
    session.school_profile,
    baseRppmDateRef.current || rppmHeader?.metadata_bab?.tanggal_dibuat,
  );
  const effectiveRppmHeader = useMemo<GenerateRppmHeaderResponse | null>(() => {
    if (!rppmHeader) return null;
    return {
      ...rppmHeader,
      metadata_bab: {
        ...rppmHeader.metadata_bab,
        tanggal_dibuat: liveRppmSignatureDate,
      },
    };
  }, [rppmHeader, liveRppmSignatureDate]);

  const effectiveGeneratedMeetings = useMemo<GeneratedMeetingResponse[]>(() => {
    if (generatedMeetings.length === 0) return generatedMeetings;
    return generatedMeetings.map((m) => ({
      ...m,
      metadata_sesi: {
        ...m.metadata_sesi,
        tanggal_dibuat: liveRppmSignatureDate,
      },
    }));
  }, [generatedMeetings, liveRppmSignatureDate]);

  return (
    <div className="flex min-h-screen flex-col text-slate-900">
      {/* Frosted Glass Header Guru */}
      <header className="glass-header no-print">
        <div className="mx-auto max-w-6xl px-4 py-3.5 sm:px-6 lg:px-8">
          <div className="flex items-center justify-between gap-4">
            <div className="flex min-w-0 items-center gap-3">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border border-slate-200/90 bg-white p-1 shadow-xs">
                <img
                  src="/brand-mark.png"
                  alt="Logo Langit Perangkat"
                  data-testid="teacher-brand-logo"
                  className="h-full w-full object-contain"
                />
              </div>
              <div className="min-w-0">
                <span className="block truncate text-base font-bold tracking-tight text-slate-900 sm:text-lg whitespace-nowrap">
                  Langit Perangkat
                </span>
                <span className="hidden text-[11px] font-medium text-slate-500 sm:block">
                  Studio RPPM &amp; LKM SMP (Fase D)
                </span>
              </div>
            </div>

            <div className="flex shrink-0 flex-wrap items-center justify-end gap-2.5 sm:gap-3.5">
              <button
                type="button"
                data-testid="btn-edit-jp-per-week"
                onClick={() => {
                  setSetupModalFocus('jp');
                  setIsSetupModalManualOpen(true);
                }}
                className="inline-flex items-center gap-1.5 rounded-xl border border-indigo-200 bg-indigo-50/90 px-3 py-1.5 text-xs font-semibold tabular-nums text-indigo-900 transition-colors hover:border-indigo-300 hover:bg-indigo-100 whitespace-nowrap"
              >
                <Clock className="h-3.5 w-3.5 text-indigo-700" aria-hidden="true" />
                <span>Alokasi: {savedJpPerWeek} JP/Minggu (Ubah)</span>
                <Pencil className="h-3 w-3 text-indigo-600" aria-hidden="true" />
              </button>

              <div className="text-right">
                <p
                  data-testid="teacher-quota-display"
                  className="text-xs font-semibold tabular-nums text-slate-800 sm:text-sm whitespace-nowrap"
                >
                  Sisa Kuota:{' '}
                  <span
                    className={
                      session.quota.remaining <= 2
                        ? 'text-red-600'
                        : 'text-emerald-700'
                    }
                  >
                    {session.quota.remaining} / {session.quota.limit}
                  </span>
                </p>
                <div className="mt-1 hidden h-1.5 w-28 overflow-hidden rounded-full bg-slate-200/80 sm:block">
                  <div
                    className={`h-full rounded-full transition-all ${
                      session.quota.remaining <= 2 ? 'bg-red-500' : 'bg-emerald-600'
                    }`}
                    style={{ width: `${quotaPct}%` }}
                  />
                </div>
              </div>

              <button
                type="button"
                onClick={onLogout}
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300/90 bg-white/85 px-3.5 py-2 text-xs font-semibold text-slate-700 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 whitespace-nowrap sm:text-sm"
              >
                <LogOut className="h-4 w-4" aria-hidden="true" />
                <span>Keluar</span>
              </button>
            </div>
          </div>

          {/* Kartu Identitas Terkunci (Read-Only) dengan Twilight Sky Backdrop */}
          <div
            data-testid="locked-teacher-identity"
            className="relative mt-4 overflow-hidden rounded-2xl border border-indigo-900/15 bg-slate-900 px-5 py-4 text-white shadow-md"
          >
            <div
              aria-hidden="true"
              className="pointer-events-none absolute inset-0 bg-cover bg-center opacity-55"
              style={{ backgroundImage: `url(${workspaceBannerBg})` }}
            />
            <div
              aria-hidden="true"
              className="pointer-events-none absolute inset-0 bg-gradient-to-r from-indigo-950/92 via-indigo-950/82 to-slate-900/84"
            />

            <div className="relative z-10 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex items-start gap-3">
                <div className="mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-xl border border-white/20 bg-white/12 text-emerald-300 backdrop-blur-sm">
                  <Lock className="h-4 w-4" aria-hidden="true" />
                </div>
                <div className="min-w-0">
                  <div className="flex flex-wrap items-baseline gap-x-2.5 gap-y-0.5">
                    <h2 className="text-base font-bold text-white">
                      {session.identitas_terkunci.full_name}
                    </h2>
                    <span className="text-xs tabular-nums text-indigo-200">
                      {formatNipDisplay(
                        session.identitas_terkunci.nip_type,
                        session.identitas_terkunci.nip,
                      )}
                    </span>
                  </div>
                  <p className="mt-0.5 text-xs text-indigo-100/90 sm:text-sm">
                    <span className="font-semibold text-emerald-300">
                      {session.identitas_terkunci.subject_area}
                    </span>
                    <span className="mx-2 text-indigo-300/70" aria-hidden="true">
                      ·
                    </span>
                    <span>{session.identitas_terkunci.school_name}</span>
                  </p>
                </div>
              </div>

              <div className="flex shrink-0 flex-col items-start gap-1.5 sm:items-end">
                <div
                  data-testid="teacher-locked-period"
                  className="rounded-xl border border-white/20 bg-white/12 px-3.5 py-1.5 text-xs font-semibold tabular-nums text-white backdrop-blur-md"
                >
                  Tahun Ajaran {session.app_settings.academic_year} • Semester{' '}
                  {session.app_settings.active_semester}
                </div>
                <button
                  type="button"
                  data-testid="btn-edit-print-signature"
                  onClick={() => {
                    setSetupModalFocus('print');
                    setIsSetupModalManualOpen(true);
                  }}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-emerald-300/35 bg-white/10 px-3 py-1.5 text-xs font-medium text-indigo-50 backdrop-blur-md transition-colors hover:border-emerald-300/65 hover:bg-white/18 cursor-pointer"
                >
                  <MapPin className="h-3.5 w-3.5 shrink-0 text-emerald-300" aria-hidden="true" />
                  <span className="truncate max-w-[260px] sm:max-w-[320px]">
                    {hasCustomPrintSettings
                      ? `Tanda Tangan: ${signaturePlaceDateDisplay}`
                      : `Atur Tempat & Tgl Cetak (${signaturePlaceDateDisplay})`}
                  </span>
                  <Pencil className="h-3 w-3 shrink-0 text-indigo-200" aria-hidden="true" />
                </button>
              </div>
            </div>
          </div>

          {/* 5 Tab Navigasi Utama Guru */}
          <nav
            role="tablist"
            aria-label="Navigasi utama Studio Guru"
            className="mt-4 flex gap-1 overflow-x-auto pb-0.5"
          >
            {[
              {
                id: 'generate' as const,
                label: 'Buat RPPM & LKM',
                icon: Layers,
              },
              {
                id: 'annual' as const,
                label: 'CP–TP–ATP & Prota/Promes',
                icon: CalendarRange,
              },
              {
                id: 'assessment' as const,
                label: 'Asesmen & Kisi-Kisi Bab',
                icon: ClipboardCheck,
              },
              {
                id: 'classrooms' as const,
                label: `Profil Rombel / Murid (${session.classrooms.length})`,
                icon: Users,
              },
              {
                id: 'school' as const,
                label: 'Kondisi Sarana',
                icon: Building2,
              },
            ].map((tab) => {
              const Icon = tab.icon;
              const active = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  data-testid={`teacher-tab-${tab.id}`}
                  aria-selected={active}
                  onClick={() => setActiveTab(tab.id)}
                  className={`inline-flex shrink-0 items-center gap-2 rounded-t-xl border-b-2 px-4 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap ${
                    active
                      ? 'border-indigo-900 bg-indigo-50/70 text-indigo-950'
                      : 'border-transparent text-slate-600 hover:border-slate-300 hover:text-slate-900'
                  }`}
                >
                  <Icon className="h-4 w-4" aria-hidden="true" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </nav>
        </div>
      </header>

      <main className="mx-auto w-full max-w-6xl flex-1 px-4 py-7 sm:px-6 lg:px-8">
        {/* TAB GURU 1: BUAT PERANGKAT RPPM + LKM (MULTI-PERTEMUAN) */}
        {activeTab === 'generate' && (
          <div className="animate-fade-in">
            {session.classrooms.length === 0 ? (
              <div className="glass-panel mx-auto max-w-2xl rounded-3xl p-8 text-center sm:p-10">
                <div className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-2xl bg-indigo-50 text-indigo-800">
                  <Users className="h-7 w-7" aria-hidden="true" />
                </div>
                <h1 className="text-xl font-bold text-slate-900">
                  Tambahkan Profil Rombel Sebelum Membuat RPPM
                </h1>
                <p className="mx-auto mt-2 max-w-lg text-sm leading-relaxed text-slate-600">
                  Lengkapi minimal satu profil rombel dan karakter murid agar perangkat RPPM, diferensiasi, serta Lembar Kerja Murid (LKM) selaras dengan kondisi nyata kelas Anda.
                </p>
                <button
                  type="button"
                  onClick={() => setActiveTab('classrooms')}
                  className="mt-6 inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-5 py-3 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 whitespace-nowrap"
                >
                  <span>Buka Tab Profil Rombel / Murid</span>
                  <ArrowRight className="h-4 w-4" aria-hidden="true" />
                </button>
              </div>
            ) : (
              <>
                <div className="no-print">
                  <div className="mb-6 border-b border-slate-200/80 pb-5">
                    <h1 className="text-2xl font-bold tracking-tight text-slate-900">
                      Buat Perangkat RPPM + LKM (Multi-Pertemuan)
                    </h1>
                    <p className="mt-1 text-sm text-slate-600">
                      Pilih rombel, Bab dari Admin, jumlah pertemuan, dan alokasi JP tiap pertemuan untuk menyusun rangkaian RPPM & LKM dalam 1 file Word (.docx).
                    </p>
                  </div>

                  <form
                    onSubmit={handleGenerateSequence}
                    className="glass-panel rounded-3xl p-5 sm:p-7"
                    noValidate
                  >
                    {formError && (
                      <div
                        role="alert"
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
                        onChange={(ed) => void handleSwitchCurriculumEdition(ed)}
                        isLoading={isSwitchingEdition}
                        disabled={isGenerating}
                        helperText="Mengubah edisi langsung memperbarui daftar Bab, CP Fokus Bab, dan prediksi JP Bab."
                        testId="teacher-rppm-edition-toggle"
                      />

                      {/* 1. Pilih Rombel */}
                      <div>
                        <label
                          htmlFor="teacher-select-classroom"
                          className="mb-1.5 block text-sm font-semibold text-slate-800"
                        >
                          1. Pilih Rombel
                        </label>
                        <select
                          id="teacher-select-classroom"
                          value={classroomId}
                          onChange={(e) => setClassroomId(e.target.value)}
                          disabled={isGenerating}
                          className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                        >
                          {session.classrooms.map((cls) => (
                            <option key={cls.id} value={cls.id}>
                              {cls.name} — Kelas {cls.grade_level} ({cls.student_count} murid)
                            </option>
                          ))}
                        </select>

                        {selectedClassroom && (
                          <p className="mt-2 text-xs text-slate-600 tabular-nums">
                            <strong className="font-semibold text-slate-800">
                              {selectedClassroom.student_count} murid
                            </strong>{' '}
                            ·{' '}
                            {getDominantVibeLabel(
                              selectedClassroom.student_profile.interaction_dynamics
                                .dominant_vibe,
                            )}{' '}
                            · Pendampingan{' '}
                            {
                              selectedClassroom.student_profile.readiness_distribution_pct
                                .needs_scaffolding
                            }
                            % / Reguler{' '}
                            {
                              selectedClassroom.student_profile.readiness_distribution_pct
                                .on_track
                            }
                            % / HOTS{' '}
                            {
                              selectedClassroom.student_profile.readiness_distribution_pct
                                .ready_for_challenge
                            }
                            %
                          </p>
                        )}
                      </div>

                      {/* 2. Pilih Bab Pembelajaran */}
                      <div className="rounded-2xl border border-indigo-200/70 bg-white/65 p-4 sm:p-5">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <label
                            htmlFor="teacher-select-chapter"
                            className="inline-flex items-center gap-2 text-sm font-semibold text-slate-900"
                          >
                            <BookOpen className="h-4 w-4 text-indigo-800" aria-hidden="true" />
                            <span>
                              2. Pilih Bab Pembelajaran (Kelas{' '}
                              {selectedClassroom?.grade_level} · Semester{' '}
                              {session.app_settings.active_semester})
                            </span>
                          </label>

                          <button
                            type="button"
                            onClick={() => void handleReloadCurriculum()}
                            disabled={isRefreshingCurriculum || isGenerating}
                            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300/90 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap"
                          >
                            <RefreshCw
                              className={`h-3.5 w-3.5 ${isRefreshingCurriculum ? 'animate-spin' : ''}`}
                              aria-hidden="true"
                            />
                            <span>Muat Ulang Data Bab</span>
                          </button>
                        </div>

                        {chapterOptions.length > 0 ? (
                          <div className="mt-3 space-y-3">
                            <select
                              id="teacher-select-chapter"
                              value={selectedChapter?.key ?? ''}
                              onChange={(e) => {
                                setSelectedChapterKey(e.target.value);
                                setFormError(null);
                              }}
                              disabled={isGenerating}
                              className="block w-full rounded-xl border border-slate-300/90 bg-white px-3.5 py-2.5 text-sm font-medium text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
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
                                testId="readonly-cp-box"
                                tone="emerald"
                                onSelectedCpChange={(cp) =>
                                  setEffectiveCpSelection({
                                    key: selectedChapter.key,
                                    text: cp,
                                  })
                                }
                              />
                            )}

                          </div>
                        ) : (
                          <div
                            data-testid="empty-chapters-notice"
                            className="mt-3 rounded-xl border border-amber-200 bg-amber-50/90 px-4 py-3.5 text-sm text-amber-950"
                          >
                            <p className="font-medium">
                              Daftar Bab untuk kelas ini pada Semester{' '}
                              {session.app_settings.active_semester} belum diinput Admin.
                            </p>
                            <p className="mt-1 text-xs text-amber-800">
                              Setelah Admin menambahkan Master CP &amp; Bab untuk mata pelajaran{' '}
                              {session.identitas_terkunci.subject_area} Kelas{' '}
                              {selectedClassroom?.grade_level}, klik tombol &ldquo;Muat Ulang Data Bab&rdquo;.
                            </p>
                          </div>
                        )}
                      </div>

                      {/* 3. Target Total JP Bab (Kelipatan JP/Minggu + Prediksi/ATP) */}
                      <div
                        data-testid="target-bab-jp-card"
                        className="rounded-2xl border border-slate-200/80 bg-white/75 p-4 sm:p-5"
                      >
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <label
                            htmlFor="input-target-bab-jp"
                            className="inline-flex items-center gap-2 text-sm font-semibold text-slate-900"
                          >
                            <SlidersHorizontal
                              className="h-4 w-4 text-indigo-800"
                              aria-hidden="true"
                            />
                            <span>
                              3. Target Total JP Bab{' '}
                              <span className="font-normal text-slate-500">
                                (Kelipatan {jpPerWeek} JP/minggu — bisa diubah manual)
                              </span>
                            </span>
                          </label>

                          <div className="flex flex-wrap items-center gap-2">
                            <span
                              data-testid="rppm-sync-jp-badge"
                              className="inline-flex items-center gap-1 rounded-md border border-emerald-200/80 bg-emerald-50/85 px-2.5 py-1 text-[11px] font-semibold tabular-nums text-emerald-900 whitespace-nowrap"
                            >
                              Acuan sinkron: {jpPerWeek} JP/minggu
                            </span>

                            {isDeviatedFromRecommendation && (
                              <button
                                type="button"
                                data-testid="btn-reset-target-jp"
                                disabled={isGenerating}
                                onClick={handleResetToRecommendation}
                                className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1 text-xs font-semibold tabular-nums text-indigo-900 transition-colors hover:bg-indigo-100 disabled:opacity-50 whitespace-nowrap"
                              >
                                <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                                <span>
                                  {hasValidAtpRef
                                    ? `Reset ke Rujukan (${recommendedJP} JP)`
                                    : `Reset ke Prediksi (${recommendedJP} JP)`}
                                </span>
                              </button>
                            )}
                          </div>
                        </div>

                        {/* Kotak Info Sumber Target Total JP Bab: Tersinkron ATP vs Prediksi Otomatis Sistem */}
                        {selectedChapter && hasValidAtpRef && matchedChapterRef && (
                          <div
                            data-testid="atp-link-info-box"
                            className="mt-3.5 rounded-xl border border-emerald-200/90 bg-emerald-50/65 px-4 py-3.5 text-xs text-slate-800"
                          >
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-2.5 py-0.5 text-[11px] font-semibold text-white">
                                <Link2 className="h-3 w-3 text-emerald-100" aria-hidden="true" />
                                <span>Tersinkron dari CP–TP–ATP</span>
                              </span>
                              <span className="text-[11px] font-semibold text-emerald-900">
                                {recommendationSourceLabel}
                              </span>
                            </div>

                            <p className="mt-2 leading-relaxed text-slate-700 tabular-nums">
                              Rujukan alokasi bab ini:{' '}
                              <strong className="font-bold text-emerald-950">
                                {recommendedJP} JP
                              </strong>{' '}
                              ({jpPerWeek} JP/minggu → rekomendasi{' '}
                              <strong className="font-bold text-emerald-900">
                                {recommendedMeetings} pertemuan
                              </strong>
                              ). Anda tetap dapat menyesuaikan manual sesuai jadwal kelas.
                            </p>

                            {matchedChapterRef.tp_list.length > 0 && (
                              <div className="mt-3 space-y-2.5 border-t border-emerald-200/70 pt-2.5">
                                <div className="flex flex-wrap items-center justify-between gap-2">
                                  <label className="inline-flex cursor-pointer items-center gap-2 text-xs font-medium text-slate-800">
                                    <input
                                      type="checkbox"
                                      data-testid="checkbox-use-atp-tp"
                                      disabled={isGenerating}
                                      checked={useAtpTpRef}
                                      onChange={(e) => setUseAtpTpRef(e.target.checked)}
                                      className="h-4 w-4 rounded border-slate-300 accent-emerald-700"
                                    />
                                    <span>
                                      Gunakan rumusan TP dari ATP sebagai acuan penyusunan RPPM
                                    </span>
                                  </label>

                                  <button
                                    type="button"
                                    data-testid="toggle-atp-tp-list"
                                    aria-expanded={isTpListExpanded}
                                    onClick={() => setIsTpListExpanded((prev) => !prev)}
                                    className="inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-900 transition-colors hover:bg-emerald-50 whitespace-nowrap"
                                  >
                                    <span>
                                      Daftar TP dari ATP ({matchedChapterRef.tp_list.length})
                                    </span>
                                    {isTpListExpanded ? (
                                      <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
                                    ) : (
                                      <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                                    )}
                                  </button>
                                </div>

                                {isTpListExpanded && (
                                  <ol
                                    data-testid="atp-tp-list-items"
                                    className="list-decimal space-y-1 rounded-lg border border-emerald-200/80 bg-white/95 py-2.5 pl-7 pr-3 text-xs leading-relaxed text-slate-700"
                                  >
                                    {matchedChapterRef.tp_list.map((tp, idx) => (
                                      <li key={`atp-tp-${idx}`}>{tp}</li>
                                    ))}
                                  </ol>
                                )}
                              </div>
                            )}
                          </div>
                        )}

                        {selectedChapter && !hasValidAtpRef && chapterPrediction && (
                          <div
                            data-testid="master-prediction-info-box"
                            className="mt-3.5 rounded-xl border border-blue-200/90 bg-blue-50/70 px-4 py-3.5 text-xs text-slate-800"
                          >
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="inline-flex items-center gap-1.5 rounded-md bg-blue-700 px-2.5 py-0.5 text-[11px] font-semibold text-white">
                                <CalendarRange className="h-3 w-3 text-blue-100" aria-hidden="true" />
                                <span>Prediksi Otomatis Sistem</span>
                              </span>
                            </div>

                            <p className="mt-2 leading-relaxed text-slate-700 tabular-nums">
                              Estimasi untuk bab ini:{' '}
                              <strong className="font-bold text-blue-950">
                                {recommendedJP} JP
                              </strong>{' '}
                              ({chapterPrediction.weeks} pekan × {jpPerWeek} JP/minggu, dibagi dari{' '}
                              {chapterPrediction.total_chapters} Bab pada Semester{' '}
                              {session.app_settings.active_semester}). Anda dapat mengubah manual atau menyusun paket CP–TP–ATP untuk angka yang lebih rinci.
                            </p>
                          </div>
                        )}

                        {/* Baris Stepper Besar (-X JP / Input / +X JP) + Sinkronisasi */}
                        <div className="mt-4 flex flex-wrap items-center gap-2.5">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              data-testid="btn-target-jp-dec"
                              aria-label={`Kurangi Target Total JP Bab sebanyak ${jpPerWeek} JP`}
                              disabled={isGenerating || safeTargetBabJp <= jpPerWeek}
                              onClick={() =>
                                applyTargetBabJpAndSync(
                                  Math.max(jpPerWeek, safeTargetBabJp - jpPerWeek),
                                )
                              }
                              className="inline-flex h-10 items-center justify-center gap-1 rounded-xl border border-slate-300 bg-white px-3.5 text-xs font-bold tabular-nums text-slate-800 transition-colors hover:border-indigo-400 hover:bg-indigo-50 hover:text-indigo-950 disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap sm:text-sm"
                            >
                              -{jpPerWeek} JP
                            </button>

                            <input
                              id="input-target-bab-jp"
                              data-testid="input-target-bab-jp"
                              aria-label={`Target Total JP Bab (minimal ${jpPerWeek} JP, kelipatan ${jpPerWeek} JP)`}
                              type="number"
                              min={jpPerWeek}
                              max={maxTargetBabJp}
                              step={jpPerWeek}
                              disabled={isGenerating}
                              value={targetBabJpInput}
                              onChange={(e) => handleTargetBabJpInputChange(e.target.value)}
                              onBlur={handleTargetBabJpInputBlur}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  handleAutoSyncMeetingsFromTarget();
                                }
                              }}
                              className="h-10 w-24 rounded-xl border border-slate-300/95 bg-white px-3 text-center text-base font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                            />

                            <button
                              type="button"
                              data-testid="btn-target-jp-inc"
                              aria-label={`Tambah Target Total JP Bab sebanyak ${jpPerWeek} JP`}
                              disabled={isGenerating || safeTargetBabJp >= maxTargetBabJp}
                              onClick={() =>
                                applyTargetBabJpAndSync(
                                  Math.min(maxTargetBabJp, safeTargetBabJp + jpPerWeek),
                                )
                              }
                              className="inline-flex h-10 items-center justify-center gap-1 rounded-xl border border-slate-300 bg-white px-3.5 text-xs font-bold tabular-nums text-slate-800 transition-colors hover:border-indigo-400 hover:bg-indigo-50 hover:text-indigo-950 disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap sm:text-sm"
                            >
                              +{jpPerWeek} JP
                            </button>
                          </div>

                          <button
                            type="button"
                            data-testid="btn-sync-meetings-from-target"
                            disabled={isGenerating}
                            onClick={handleAutoSyncMeetingsFromTarget}
                            className="inline-flex h-10 items-center gap-1.5 rounded-xl border border-indigo-300/90 bg-white px-3.5 text-xs font-semibold text-indigo-900 transition-colors hover:bg-indigo-50 disabled:opacity-50 whitespace-nowrap"
                          >
                            <span>Sesuaikan Jumlah Pertemuan Otomatis</span>
                          </button>
                        </div>

                        {/* Deretan Pilihan Cepat Kelipatan Pekan (1 mgg .. 6 mgg) */}
                        <div
                          aria-label="Pilihan cepat kelipatan pekan"
                          className="mt-3 flex flex-wrap items-center gap-1.5"
                        >
                          {QUICK_WEEK_MULTIPLES.map((weeks) => {
                            const jpOption = weeks * jpPerWeek;
                            const isActive = safeTargetBabJp === jpOption;
                            return (
                              <button
                                key={`quick-week-${weeks}`}
                                type="button"
                                data-testid={`btn-quick-week-${weeks}`}
                                disabled={isGenerating || jpOption > maxTargetBabJp}
                                onClick={() => applyTargetBabJpAndSync(jpOption)}
                                className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold tabular-nums transition-colors duration-75 whitespace-nowrap ${
                                  isActive
                                    ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                                    : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:bg-indigo-50/60 hover:text-indigo-950'
                                }`}
                              >
                                {weeks} mgg ({jpOption} JP)
                              </button>
                            );
                          })}
                        </div>

                        {/* Keterangan Dinamis Minimal JP & Menit */}
                        <p
                          data-testid="target-jp-dynamic-hint"
                          className="mt-2.5 text-xs font-medium tabular-nums text-slate-600"
                        >
                          Minimal {jpPerWeek} JP · ≈{' '}
                          {calculateTotalMinutes(safeTargetBabJp, jpDuration)} menit (kelipatan{' '}
                          {jpPerWeek} JP/minggu)
                        </p>
                      </div>

                      {/* 4. Jumlah Pertemuan (1 sampai 10) */}
                      <div>
                        <label
                          htmlFor="input-total-meetings"
                          className="mb-1.5 block text-sm font-semibold text-slate-800"
                        >
                          4. Jumlah Pertemuan
                        </label>
                        <div className="flex flex-wrap items-center gap-2">
                          {QUICK_MEETINGS.map((count) => (
                            <button
                              key={count}
                              type="button"
                              disabled={isGenerating}
                              onClick={() => handleTotalMeetingsChange(count)}
                              className={`rounded-xl border px-3.5 py-2 text-xs font-semibold tabular-nums transition-colors whitespace-nowrap sm:text-sm ${
                                totalMeetings === count
                                  ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                                  : 'border-slate-300/90 bg-white/90 text-slate-700 hover:border-indigo-300 hover:bg-white'
                              }`}
                            >
                              {count} Pertemuan
                            </button>
                          ))}
                          <div className="flex items-center gap-1.5">
                            <input
                              id="input-total-meetings"
                              data-testid="input-total-meetings"
                              aria-label="Jumlah pertemuan (1 sampai 10)"
                              type="number"
                              min={1}
                              max={10}
                              disabled={isGenerating}
                              value={totalMeetings}
                              onChange={(e) => {
                                const v = Number(e.target.value);
                                if (!Number.isNaN(v)) {
                                  handleTotalMeetingsChange(v);
                                }
                              }}
                              className="w-16 rounded-xl border border-slate-300/90 bg-white px-2.5 py-2 text-center text-sm font-semibold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none"
                            />
                            <span className="text-xs font-medium text-slate-500">
                              (maks. 10)
                            </span>
                          </div>
                        </div>

                        <div
                          data-testid="meetings-quota-info"
                          className="mt-2.5 rounded-xl border border-indigo-200/70 bg-indigo-50/65 px-3.5 py-2.5 text-xs leading-relaxed text-indigo-950"
                        >
                          Membuat{' '}
                          <strong className="font-bold tabular-nums">
                            {totalMeetings} perangkat RPPM
                          </strong>{' '}
                          lengkap dengan{' '}
                          <strong className="font-bold tabular-nums">
                            {totalMeetings} Lembar Kerja Murid (LKM)
                          </strong>{' '}
                          secara berkesinambungan (menggunakan{' '}
                          <strong className="font-bold tabular-nums">
                            {totalMeetings} kuota
                          </strong>
                          ).
                        </div>
                      </div>

                      {/* 5. Panel Alokasi JP per Pertemuan */}
                      <div
                        data-testid="per-meeting-jp-panel"
                        className="rounded-2xl border border-indigo-200/70 bg-white/70 p-4 sm:p-5"
                      >
                        <div className="flex flex-col gap-3">
                          <div>
                            <h2 className="inline-flex items-center gap-2 text-sm font-semibold text-slate-900">
                              <Clock className="h-4 w-4 text-emerald-700" aria-hidden="true" />
                              <span>5. Alokasi JP per Pertemuan</span>
                            </h2>
                            <p className="mt-0.5 text-xs text-slate-600">
                              Atur jumlah JP masing-masing pertemuan secara fleksibel (1 JP ={' '}
                              <span className="font-semibold tabular-nums">{jpDuration} menit</span>
                              ).
                            </p>
                          </div>

                          {/* Tombol Pola Cepat Terhubung ke Target JP Bab */}
                          <div
                            aria-label="Pola cepat alokasi JP"
                            className="flex flex-wrap items-center gap-1.5"
                          >
                            <button
                              type="button"
                              data-testid="btn-pattern-even"
                              disabled={isGenerating}
                              onClick={handleApplyEvenTarget}
                              className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold tabular-nums transition-colors duration-75 whitespace-nowrap ${
                                activePattern === 'even'
                                  ? 'border-indigo-900 bg-indigo-900 text-white shadow-xs'
                                  : 'border-indigo-300/90 bg-indigo-50/70 text-indigo-900 hover:bg-indigo-100'
                              }`}
                            >
                              Bagi Rata Target ({safeTargetBabJp} JP)
                            </button>

                            <button
                              type="button"
                              data-testid="btn-pattern-3-2"
                              disabled={isGenerating}
                              onClick={() => handleApplyAlternatingPattern('3+2')}
                              className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors duration-75 whitespace-nowrap ${
                                activePattern === '3_2'
                                  ? 'border-emerald-700 bg-emerald-700 text-white shadow-xs'
                                  : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                              }`}
                            >
                              Pecah Pola 3 + 2 JP
                            </button>

                            <button
                              type="button"
                              data-testid="btn-pattern-2-3"
                              disabled={isGenerating}
                              onClick={() => handleApplyAlternatingPattern('2+3')}
                              className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors duration-75 whitespace-nowrap ${
                                activePattern === '2_3'
                                  ? 'border-emerald-700 bg-emerald-700 text-white shadow-xs'
                                  : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                              }`}
                            >
                              Pecah Pola 2 + 3 JP
                            </button>

                            <button
                              type="button"
                              data-testid="btn-pattern-uniform-2"
                              disabled={isGenerating}
                              onClick={() => handleApplyUniformPattern('uniform_2')}
                              className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors duration-75 whitespace-nowrap ${
                                activePattern === 'uniform_2'
                                  ? 'border-emerald-700 bg-emerald-700 text-white shadow-xs'
                                  : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                              }`}
                            >
                              Seragam 2 JP
                            </button>

                            <button
                              type="button"
                              data-testid="btn-pattern-uniform-3"
                              disabled={isGenerating}
                              onClick={() => handleApplyUniformPattern('uniform_3')}
                              className={`rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors duration-75 whitespace-nowrap ${
                                activePattern === 'uniform_3'
                                  ? 'border-emerald-700 bg-emerald-700 text-white shadow-xs'
                                  : 'border-slate-300/90 bg-white text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                              }`}
                            >
                              Seragam 3 JP
                            </button>
                          </div>
                        </div>

                        {/* Daftar Baris / Kartu per Pertemuan */}
                        <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
                          {jpPerMeeting.map((jpVal, idx) => {
                            const meetingNumber = idx + 1;
                            const safeJpVal = clampJp(jpVal);
                            const minutesVal = calculateTotalMinutes(safeJpVal, jpDuration);
                            return (
                              <div
                                key={`jp-meeting-card-${meetingNumber}`}
                                data-testid={`meeting-jp-row-${meetingNumber}`}
                                className="flex flex-col justify-between gap-2.5 rounded-xl border border-slate-200/90 bg-white/95 p-3.5 shadow-2xs"
                              >
                                <div className="flex items-center justify-between gap-2">
                                  <label
                                    htmlFor={`jp-meeting-input-${meetingNumber}`}
                                    className="text-xs font-bold text-indigo-950 sm:text-sm"
                                  >
                                    Pertemuan {meetingNumber}
                                  </label>
                                  <span
                                    data-testid={`jp-minutes-${meetingNumber}`}
                                    className="text-xs font-semibold tabular-nums text-emerald-700"
                                  >
                                    {safeJpVal} JP • {minutesVal} menit
                                  </span>
                                </div>

                                <div className="flex items-center gap-1.5">
                                  <button
                                    type="button"
                                    disabled={isGenerating || safeJpVal <= 1}
                                    onClick={() =>
                                      handleUpdateMeetingJp(idx, safeJpVal - 1)
                                    }
                                    aria-label={`Kurangi JP Pertemuan ${meetingNumber}`}
                                    className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-slate-300 bg-slate-50 text-slate-700 transition-colors hover:border-indigo-400 hover:bg-indigo-50 hover:text-indigo-900 disabled:cursor-not-allowed disabled:opacity-45"
                                  >
                                    <Minus className="h-4 w-4" aria-hidden="true" />
                                  </button>

                                  <input
                                    id={`jp-meeting-input-${meetingNumber}`}
                                    data-testid={`jp-input-${meetingNumber}`}
                                    aria-label={`Jumlah JP Pertemuan ${meetingNumber}`}
                                    type="number"
                                    min={1}
                                    max={12}
                                    disabled={isGenerating}
                                    value={safeJpVal}
                                    onChange={(e) => {
                                      const v = Number(e.target.value);
                                      if (!Number.isNaN(v)) {
                                        handleUpdateMeetingJp(idx, v);
                                      }
                                    }}
                                    className="h-9 w-full min-w-0 rounded-lg border border-slate-300 bg-white px-2 text-center text-sm font-bold tabular-nums text-slate-900 focus:border-indigo-700 focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                                  />

                                  <button
                                    type="button"
                                    disabled={isGenerating || safeJpVal >= 12}
                                    onClick={() =>
                                      handleUpdateMeetingJp(idx, safeJpVal + 1)
                                    }
                                    aria-label={`Tambah JP Pertemuan ${meetingNumber}`}
                                    className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-slate-300 bg-slate-50 text-slate-700 transition-colors hover:border-indigo-400 hover:bg-indigo-50 hover:text-indigo-900 disabled:cursor-not-allowed disabled:opacity-45"
                                  >
                                    <Plus className="h-4 w-4" aria-hidden="true" />
                                  </button>
                                </div>
                              </div>
                            );
                          })}
                        </div>

                        {/* Ringkasan Perbandingan Real-Time Total JP vs Target Bab */}
                        <div
                          data-testid="total-jp-summary"
                          className={`mt-4 flex flex-col gap-1.5 rounded-xl border px-3.5 py-2.5 text-xs font-semibold tabular-nums sm:flex-row sm:items-center sm:justify-between sm:text-sm ${
                            jpDiffFromTarget === 0
                              ? 'border-emerald-200/90 bg-emerald-50/80 text-emerald-950'
                              : 'border-amber-300/90 bg-amber-50/85 text-amber-950'
                          }`}
                        >
                          <span className="inline-flex items-center gap-1.5">
                            {jpDiffFromTarget === 0 ? (
                              <CheckCircle2
                                className="h-4 w-4 shrink-0 text-emerald-600"
                                aria-hidden="true"
                              />
                            ) : (
                              <AlertCircle
                                className="h-4 w-4 shrink-0 text-amber-600"
                                aria-hidden="true"
                              />
                            )}
                            <span>
                              {jpDiffFromTarget === 0
                                ? `Total: ${totalJpAll} JP (${totalMinutesAll} menit) — Sesuai Target Bab`
                                : `Total: ${totalJpAll} JP (${totalMinutesAll} menit) — Selisih ${
                                    jpDiffFromTarget > 0
                                      ? `+${jpDiffFromTarget}`
                                      : jpDiffFromTarget
                                  } JP dari Target Bab (${safeTargetBabJp} JP), tetap dapat diproses`}
                            </span>
                          </span>
                          <span
                            className={`text-xs font-medium ${
                              jpDiffFromTarget === 0 ? 'text-emerald-800' : 'text-amber-800'
                            }`}
                          >
                            {jpPerMeeting.map((jp, i) => `P${i + 1}: ${jp} JP`).join(' · ')}
                          </span>
                        </div>
                      </div>

                      {/* 6. Fokus Subtopik / Catatan Khusus */}
                      <div>
                        <label
                          htmlFor="input-topic-focus"
                          className="mb-1.5 block text-sm font-semibold text-slate-800"
                        >
                          6. Fokus Subtopik / Catatan Khusus{' '}
                          <span className="font-normal text-slate-500">(Opsional)</span>
                        </label>
                        <textarea
                          id="input-topic-focus"
                          rows={2}
                          disabled={isGenerating}
                          value={topicFocus}
                          onChange={(e) => setTopicFocus(e.target.value)}
                          placeholder="Kosongkan agar sistem otomatis membagi subtopik Bab secara berurutan dari Pertemuan 1 hingga Pertemuan ke-N."
                          className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                        />
                      </div>

                      {/* 2-Stage Live Progress Bar (Tahap 1 Kerangka Induk -> Tahap 2 Pertemuan 1..N) */}
                      {isGenerating && (
                        <div
                          role="status"
                          aria-live="polite"
                          data-testid="multi-meeting-progress"
                          className="rounded-xl border border-indigo-200 bg-indigo-50/85 p-4"
                        >
                          <div className="flex items-center justify-between gap-3">
                            <div className="flex items-center gap-2.5">
                              <Loader2
                                className="h-5 w-5 shrink-0 animate-spin text-indigo-800"
                                aria-hidden="true"
                              />
                              <p className="text-sm font-semibold text-indigo-950 tabular-nums">
                                {generationStage === 'header'
                                  ? 'Menyusun Kerangka Induk RPPM 1 Bab (Identifikasi, Desain Pembelajaran & Asesmen Bab)...'
                                  : `Menyusun Langkah Pembelajaran & LKM Pertemuan ${currentMeetingStep} dari ${targetMeetingsCount} (${currentMeetingJp} JP)...`}
                              </p>
                            </div>
                            <span className="text-xs font-bold tabular-nums text-indigo-900">
                              {progressPct}%
                            </span>
                          </div>
                          <div className="mt-3 h-2 w-full overflow-hidden rounded-full bg-indigo-200">
                            <div
                              className="h-full rounded-full bg-indigo-800 transition-all duration-300"
                              style={{ width: `${progressPct}%` }}
                            />
                          </div>
                        </div>
                      )}

                      {/* Primary Submit Action */}
                      <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200/80 pt-5 sm:flex-row sm:items-center">
                        <p className="text-xs text-slate-600">
                          File Word resmi RPPM 1 Bab Utuh + semua LKM (.docx) akan otomatis terunduh setelah selesai disusun.
                        </p>
                        <button
                          type="submit"
                          disabled={isGenerating || !selectedChapter}
                          className="inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-900 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-950/15 transition-all hover:bg-indigo-800 disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
                        >
                          {isGenerating ? (
                            <>
                              <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                              <span>
                                {generationStage === 'header'
                                  ? 'Menyusun Kerangka Bab...'
                                  : `Menyusun Pertemuan (${currentMeetingStep}/${targetMeetingsCount})...`}
                              </span>
                            </>
                          ) : (
                            <>
                              <FileDown className="h-4 w-4" aria-hidden="true" />
                              <span>
                                Buat Perangkat RPPM &amp; LKM ({totalMeetings} Pertemuan)
                              </span>
                            </>
                          )}
                        </button>
                      </div>
                    </div>
                  </form>
                </div>

                {/* 1-Bab Utuh Result Preview */}
                <div ref={previewRef} className="scroll-mt-4">
                  <MeetingResultPreview
                    rppmHeader={effectiveRppmHeader}
                    meetings={effectiveGeneratedMeetings}
                    autoDownloadedFilename={autoDownloadedFilename}
                    onNotify={onNotify}
                  />
                </div>
              </>
            )}
          </div>
        )}

        {/* TAB GURU 2: CP-TP-ATP & PROTA/PROMES */}
        {activeTab === 'annual' && (
          <AnnualPlanTab
            session={session}
            curriculumEdition={curriculumEdition}
            isSwitchingEdition={isSwitchingEdition}
            onChangeCurriculumEdition={(ed) => void handleSwitchCurriculumEdition(ed)}
            onUpdateSession={onUpdateSession}
            onForceLogout={onForceLogout}
            onNotify={onNotify}
          />
        )}

        {/* TAB GURU 3: ASESMEN & KISI-KISI BAB */}
        {activeTab === 'assessment' && (
          <AssessmentBuilderTab
            mode="teacher"
            sessionToken={session.session_token}
            appSettings={session.app_settings}
            curriculum={session.curriculum}
            curriculumEdition={curriculumEdition}
            isSwitchingEdition={isSwitchingEdition}
            onChangeCurriculumEdition={(ed) => void handleSwitchCurriculumEdition(ed)}
            identitasTerkunci={session.identitas_terkunci}
            schoolProfile={session.school_profile}
            quota={session.quota}
            onQuotaUpdated={(nextQuota) =>
              onUpdateSession((prev) => ({ ...prev, quota: nextQuota }))
            }
            onForceLogout={onForceLogout}
            onNotify={onNotify}
          />
        )}

        {/* TAB GURU 3: PROFIL ROMBEL / KARAKTER MURID */}
        {activeTab === 'classrooms' && (
          <ClassroomsTab
            classrooms={session.classrooms}
            onSaveClassroom={handleSaveClassroom}
            onDeleteClassroom={handleDeleteClassroom}
          />
        )}

        {/* TAB GURU 3: KONDISI SARANA & LINGKUNGAN BELAJAR */}
        {activeTab === 'school' && (
          <SchoolProfileTab
            key={JSON.stringify(session.school_profile)}
            profile={session.school_profile}
            onSave={handleSaveSchoolProfile}
          />
        )}
      </main>

      <footer className="glass-header no-print border-t border-slate-200/80 py-4 text-center text-xs text-slate-600">
        Langit Perangkat · Dokumen diproses langsung ke perangkat Anda tanpa disimpan di server
      </footer>

      <TeacherSetupModal
        isOpen={showSetupModal}
        isMandatory={isOnboardingRequired}
        identitas={session.identitas_terkunci}
        initialJpPerWeek={session.school_profile.default_jp_per_week}
        initialEdition={curriculumEdition}
        initialPrintCity={session.school_profile.print_city}
        initialPrintDate={session.school_profile.print_date}
        initialFocusSection={setupModalFocus}
        onSave={handleSaveOnboardingJp}
        onClose={
          isOnboardingRequired
            ? undefined
            : () => setIsSetupModalManualOpen(false)
        }
      />
    </div>
  );
}
