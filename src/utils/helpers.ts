import type {
  AnnualChapterRef,
  AnnualGradeRef,
  AnnualPlanDokumen,
  AppSettings,
  AssessmentQuestionItem,
  AssessmentType,
  Classroom,
  ClassroomPayload,
  CurriculumEdition,
  CurriculumMasterItem,
  DominantVibe,
  FullAssessmentPackage,
  GenerateAnnualPlanResponse,
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  IdentitasTerkunci,
  KisiKisiItem,
  NipType,
  PromesRowItem,
  QuotaInfo,
  ReadinessDistributionPct,
  RekapProporsiAsesmen,
  SaveClassroomResponse,
  SchoolProfile,
  SelectableChapterOption,
  SemesterType,
  TeacherAccount,
  UsageLogItem,
} from '../types';

export const SMP_SUBJECT_OPTIONS: readonly string[] = [
  'Matematika',
  'Bahasa Indonesia',
  'Bahasa Inggris',
  'IPA',
  'IPS',
  'Pendidikan Pancasila',
  'Informatika',
  'PAI dan Budi Pekerti',
  'PJOK',
  'Seni Budaya',
  'Prakarya',
  'Bahasa Jawa',
  'Bimbingan Konseling',
];

export const DEFAULT_SCHOOL_PROFILE: SchoolProfile = {
  environment: {
    region_type: 'perkotaan',
    local_context_tags: ['umkm_lokal'],
    local_wisdom_notes: '',
  },
  infrastructure: {
    projector_availability: 'shared_limited',
    internet_in_classroom: 'unstable',
    student_device_policy: 'limited',
  },
  school_culture: {
    jp_duration_minutes: 40,
  },
};

export function normalizeNipType(value: unknown): NipType {
  if (typeof value === 'string' && value.trim().toUpperCase() === 'NIPPPK') {
    return 'NIPPPK';
  }
  return 'NIP';
}

export function normalizeSemester(value: unknown): SemesterType {
  if (typeof value === 'string' && value.trim().toLowerCase() === 'genap') {
    return 'Genap';
  }
  return 'Ganjil';
}

export function formatNipDisplay(nipType: NipType | string | undefined, nip: string | undefined): string {
  const type = normalizeNipType(nipType);
  const cleaned = (nip ?? '').trim();
  if (!cleaned) return `${type}. -`;
  return `${type}. ${cleaned}`;
}

export function normalizeAppSettings(raw?: Partial<AppSettings> | null): AppSettings {
  return {
    active_semester: normalizeSemester(raw?.active_semester),
    academic_year:
      typeof raw?.academic_year === 'string' && raw.academic_year.trim().length > 0
        ? raw.academic_year.trim()
        : '2026/2027',
  };
}

export function normalizeIdentitas(raw?: Partial<IdentitasTerkunci> | null): IdentitasTerkunci {
  return {
    full_name: typeof raw?.full_name === 'string' ? raw.full_name.trim() : '',
    nip_type: normalizeNipType(raw?.nip_type),
    nip: typeof raw?.nip === 'string' ? raw.nip.trim() : '',
    subject_area: typeof raw?.subject_area === 'string' ? raw.subject_area.trim() : '',
    school_name: typeof raw?.school_name === 'string' ? raw.school_name.trim() : '',
    principal_name: typeof raw?.principal_name === 'string' ? raw.principal_name.trim() : '',
    principal_nip_type: normalizeNipType(raw?.principal_nip_type),
    principal_nip: typeof raw?.principal_nip === 'string' ? raw.principal_nip.trim() : '',
    ...(raw?.is_anonymous === true ? { is_anonymous: true } : {}),
  };
}

export function getDefaultJpForSubject(subject: string): number {
  const norm = subject.trim().toLowerCase();
  if (
    norm === 'matematika' ||
    norm === 'ipa' ||
    norm === 'ilmu pengetahuan alam' ||
    norm === 'bahasa indonesia'
  ) {
    return 5;
  }
  return 4;
}

export function getUniqueCurriculumSubjects(curriculum: CurriculumMasterItem[]): string[] {
  const seen = new Set<string>();
  const subjects: string[] = [];
  for (const item of curriculum) {
    const s = (item.subject_area ?? '').trim();
    if (!s) continue;
    const key = s.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      subjects.push(s);
    }
  }
  if (subjects.length === 0) {
    return [...SMP_SUBJECT_OPTIONS];
  }
  return subjects.sort((a, b) => a.localeCompare(b, 'id'));
}

export function normalizeQuota(raw?: Partial<QuotaInfo> | null): QuotaInfo {
  const limit =
    typeof raw?.limit === 'number' && Number.isFinite(raw.limit) ? Math.max(0, raw.limit) : 20;
  const used =
    typeof raw?.used === 'number' && Number.isFinite(raw.used) ? Math.max(0, raw.used) : 0;
  const remaining =
    typeof raw?.remaining === 'number' && Number.isFinite(raw.remaining)
      ? Math.max(0, raw.remaining)
      : Math.max(0, limit - used);
  return { limit, used, remaining };
}

export function normalizeAnnualPlanRefs(
  raw: unknown,
): Record<string, AnnualGradeRef> | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const result: Record<string, AnnualGradeRef> = {};
  for (const [key, val] of Object.entries(raw as Record<string, unknown>)) {
    if (!val || typeof val !== 'object' || Array.isArray(val)) continue;
    const obj = val as Record<string, unknown>;
    const gradeLevel = safeNumber(obj.grade_level, Number(key) || 7) || 7;
    const jpPerWeek = Math.max(1, Math.min(12, safeNumber(obj.jp_per_week, 4) || 4));
    const tahunAjaran =
      typeof obj.tahun_ajaran === 'string' && obj.tahun_ajaran.trim().length > 0
        ? obj.tahun_ajaran.trim()
        : '2026/2027';
    const updatedAt =
      typeof obj.updated_at === 'string' && obj.updated_at.trim().length > 0
        ? obj.updated_at.trim()
        : new Date().toISOString();

    const rawChapters = Array.isArray(obj.chapters) ? obj.chapters : [];
    const chapters: AnnualChapterRef[] = [];
    for (const ch of rawChapters) {
      if (!ch || typeof ch !== 'object' || Array.isArray(ch)) continue;
      const chObj = ch as Record<string, unknown>;
      const bab = typeof chObj.bab === 'string' ? chObj.bab.trim() : '';
      if (!bab) continue;
      const totalJp = safeNumber(chObj.total_jp, 0);
      if (totalJp <= 0) continue;
      const tpList = Array.isArray(chObj.tp_list)
        ? chObj.tp_list
            .map((t) => (typeof t === 'string' ? t.trim() : ''))
            .filter((t) => t.length > 0)
        : [];
      chapters.push({
        bab,
        semester: normalizeSemester(chObj.semester),
        total_jp: totalJp,
        tp_list: tpList,
      });
    }

    if (chapters.length > 0) {
      result[String(key)] = {
        grade_level: gradeLevel,
        tahun_ajaran: tahunAjaran,
        jp_per_week: jpPerWeek,
        updated_at: updatedAt,
        chapters,
      };
    }
  }
  return Object.keys(result).length > 0 ? result : undefined;
}

export function normalizeCurriculumEdition(raw: unknown): CurriculumEdition {
  if (typeof raw === 'string' && raw.trim().toLowerCase() === 'cp_lama') {
    return 'cp_lama';
  }
  return 'cp_baru';
}

export function getCurriculumEditionLabel(
  edition?: CurriculumEdition | string | null,
): string {
  return normalizeCurriculumEdition(edition) === 'cp_lama'
    ? 'CP Lama (2021)'
    : 'CP Baru (2023–2026)';
}

export function getCurriculumEditionShortLabel(
  edition?: CurriculumEdition | string | null,
): string {
  return normalizeCurriculumEdition(edition) === 'cp_lama' ? 'CP Lama' : 'CP Baru';
}

export function filterCurriculumByEdition(
  curriculum: CurriculumMasterItem[],
  edition: CurriculumEdition,
  subjectArea?: string,
): CurriculumMasterItem[] {
  const scoped = subjectArea
    ? curriculum.filter(
        (item) =>
          item.subject_area.trim().toLowerCase() === subjectArea.trim().toLowerCase(),
      )
    : curriculum;

  if (scoped.length === 0) return [];
  const exact = scoped.filter(
    (item) => normalizeCurriculumEdition(item.curriculum_edition) === edition,
  );
  return exact.length > 0 ? exact : scoped;
}

export const INDONESIAN_MONTH_NAMES: readonly string[] = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

export function normalizePrintCity(raw: unknown): string {
  if (typeof raw !== 'string') return '';
  return raw
    .trim()
    .replace(/,+\s*$/, '')
    .replace(/\s{2,}/g, ' ')
    .trim()
    .slice(0, 80);
}

export function normalizePrintDateIso(raw: unknown): string {
  if (typeof raw !== 'string') return '';
  const trimmed = raw.trim();
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (!match) return '';
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) {
    return '';
  }
  const probe = new Date(Date.UTC(year, month - 1, day));
  if (
    probe.getUTCFullYear() !== year ||
    probe.getUTCMonth() !== month - 1 ||
    probe.getUTCDate() !== day
  ) {
    return '';
  }
  return trimmed;
}

export function getTodayIsoDate(now: Date = new Date()): string {
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

export function formatIndonesianDateFromIso(isoDate: string): string {
  const normalized = normalizePrintDateIso(isoDate);
  if (!normalized) return '';
  const [yearStr, monthStr, dayStr] = normalized.split('-');
  const monthIdx = Number(monthStr) - 1;
  const day = Number(dayStr);
  const monthName = INDONESIAN_MONTH_NAMES[monthIdx];
  if (!monthName) return '';
  return `${day} ${monthName} ${yearStr}`;
}

export function formatTodayIndonesian(now: Date = new Date()): string {
  return formatIndonesianDateFromIso(getTodayIsoDate(now));
}

export function formatSignaturePlaceAndDate(
  profile?: Pick<SchoolProfile, 'print_city' | 'print_date'> | null,
  fallbackDate?: string,
  now: Date = new Date(),
): string {
  const city = normalizePrintCity(profile?.print_city);
  const customDateFormatted = formatIndonesianDateFromIso(
    normalizePrintDateIso(profile?.print_date),
  );

  if (customDateFormatted) {
    return city ? `${city}, ${customDateFormatted}` : customDateFormatted;
  }

  const trimmedFallback = typeof fallbackDate === 'string' ? fallbackDate.trim() : '';
  if (city) {
    let datePart = trimmedFallback;
    if (datePart.includes(',')) {
      const afterComma = datePart.slice(datePart.indexOf(',') + 1).trim();
      if (/\d/.test(afterComma)) {
        datePart = afterComma;
      }
    }
    if (!datePart) {
      datePart = formatTodayIndonesian(now);
    }
    return `${city}, ${datePart}`;
  }

  return trimmedFallback || formatTodayIndonesian(now);
}

export function normalizeSchoolProfile(raw?: Partial<SchoolProfile> | null): SchoolProfile {
  const refs = normalizeAnnualPlanRefs(raw?.annual_plan_refs);
  const rawDefaultJp = Number(raw?.default_jp_per_week);
  const hasValidDefaultJp =
    Number.isFinite(rawDefaultJp) && rawDefaultJp >= 1 && rawDefaultJp <= 12;
  const onboardingConfirmed = raw?.onboarding_confirmed === true;
  const hasEdition =
    typeof raw?.curriculum_edition === 'string' &&
    (raw.curriculum_edition === 'cp_baru' || raw.curriculum_edition === 'cp_lama');
  const printCity = normalizePrintCity(raw?.print_city);
  const printDate = normalizePrintDateIso(raw?.print_date);

  return {
    environment: {
      region_type: raw?.environment?.region_type ?? DEFAULT_SCHOOL_PROFILE.environment.region_type,
      local_context_tags: Array.isArray(raw?.environment?.local_context_tags)
        ? raw.environment.local_context_tags.filter(
            (t): t is string => typeof t === 'string' && t.trim().length > 0,
          )
        : [],
      local_wisdom_notes:
        typeof raw?.environment?.local_wisdom_notes === 'string'
          ? raw.environment.local_wisdom_notes
          : '',
    },
    infrastructure: {
      projector_availability:
        raw?.infrastructure?.projector_availability ??
        DEFAULT_SCHOOL_PROFILE.infrastructure.projector_availability,
      internet_in_classroom:
        raw?.infrastructure?.internet_in_classroom ??
        DEFAULT_SCHOOL_PROFILE.infrastructure.internet_in_classroom,
      student_device_policy:
        raw?.infrastructure?.student_device_policy ??
        DEFAULT_SCHOOL_PROFILE.infrastructure.student_device_policy,
    },
    school_culture: {
      jp_duration_minutes:
        typeof raw?.school_culture?.jp_duration_minutes === 'number' &&
        raw.school_culture.jp_duration_minutes >= 20 &&
        raw.school_culture.jp_duration_minutes <= 90
          ? raw.school_culture.jp_duration_minutes
          : 40,
    },
    ...(refs ? { annual_plan_refs: refs } : {}),
    ...(hasValidDefaultJp ? { default_jp_per_week: Math.round(rawDefaultJp) } : {}),
    ...(onboardingConfirmed ? { onboarding_confirmed: true } : {}),
    ...(hasEdition ? { curriculum_edition: raw.curriculum_edition } : {}),
    ...(printCity ? { print_city: printCity } : {}),
    ...(printDate ? { print_date: printDate } : {}),
  };
}

export function needsTeacherOnboarding(profile?: Partial<SchoolProfile> | null): boolean {
  const jp = Number(profile?.default_jp_per_week);
  return (
    profile?.onboarding_confirmed !== true ||
    !Number.isFinite(jp) ||
    jp < 1 ||
    jp > 12
  );
}

export function getSavedJpPerWeek(profile?: Partial<SchoolProfile> | null): number {
  const jp = Number(profile?.default_jp_per_week);
  return Number.isFinite(jp) && jp >= 1 && jp <= 12 ? Math.round(jp) : 4;
}

export function mergeSchoolProfilePreservingMeta(
  base: SchoolProfile,
  patch: Partial<SchoolProfile>,
): SchoolProfile {
  const mergedRefs =
    patch.annual_plan_refs !== undefined
      ? patch.annual_plan_refs
      : base.annual_plan_refs;
  const mergedDefaultJp =
    patch.default_jp_per_week !== undefined
      ? patch.default_jp_per_week
      : base.default_jp_per_week;
  const mergedOnboarding =
    patch.onboarding_confirmed !== undefined
      ? patch.onboarding_confirmed
      : base.onboarding_confirmed;
  const mergedEdition =
    patch.curriculum_edition !== undefined
      ? patch.curriculum_edition
      : base.curriculum_edition;
  const mergedPrintCity =
    patch.print_city !== undefined ? patch.print_city : base.print_city;
  const mergedPrintDate =
    patch.print_date !== undefined ? patch.print_date : base.print_date;

  return normalizeSchoolProfile({
    ...base,
    ...patch,
    environment: patch.environment ?? base.environment,
    infrastructure: patch.infrastructure ?? base.infrastructure,
    school_culture: patch.school_culture ?? base.school_culture,
    ...(mergedRefs ? { annual_plan_refs: mergedRefs } : {}),
    ...(mergedDefaultJp !== undefined ? { default_jp_per_week: mergedDefaultJp } : {}),
    ...(mergedOnboarding !== undefined ? { onboarding_confirmed: mergedOnboarding } : {}),
    ...(mergedEdition !== undefined ? { curriculum_edition: mergedEdition } : {}),
    ...(mergedPrintCity !== undefined ? { print_city: mergedPrintCity } : {}),
    ...(mergedPrintDate !== undefined ? { print_date: mergedPrintDate } : {}),
  });
}

export function normalizeClassroom(raw: Partial<Classroom>): Classroom {
  const grade = raw.grade_level === 7 || raw.grade_level === 8 || raw.grade_level === 9
    ? raw.grade_level
    : 7;
  const dist = raw.student_profile?.readiness_distribution_pct;
  const needs = typeof dist?.needs_scaffolding === 'number' ? dist.needs_scaffolding : 25;
  const onTrack = typeof dist?.on_track === 'number' ? dist.on_track : 55;
  const ready = typeof dist?.ready_for_challenge === 'number' ? dist.ready_for_challenge : 20;
  const sum = needs + onTrack + ready;

  return {
    id: typeof raw.id === 'string' && raw.id ? raw.id : `rombel-${Date.now()}`,
    grade_level: grade,
    name: typeof raw.name === 'string' ? raw.name : 'Rombel',
    student_count:
      typeof raw.student_count === 'number' && raw.student_count > 0
        ? Math.round(raw.student_count)
        : 32,
    student_profile: {
      interaction_dynamics: {
        dominant_vibe:
          raw.student_profile?.interaction_dynamics?.dominant_vibe ?? 'kolaboratif_mandiri',
      },
      readiness_distribution_pct:
        sum === 100
          ? { needs_scaffolding: needs, on_track: onTrack, ready_for_challenge: ready }
          : { needs_scaffolding: 25, on_track: 55, ready_for_challenge: 20 },
      special_needs: {
        has_special_needs: Boolean(raw.student_profile?.special_needs?.has_special_needs),
        accommodations: Array.isArray(raw.student_profile?.special_needs?.accommodations)
          ? raw.student_profile.special_needs.accommodations.filter(
              (a): a is string => typeof a === 'string' && a.trim().length > 0,
            )
          : [],
      },
    },
  };
}

export function parseSafeChapters(rawChapters: unknown): string[] {
  if (Array.isArray(rawChapters)) {
    return rawChapters
      .map((ch) => (typeof ch === 'string' ? ch.trim() : ''))
      .filter((ch) => ch.length > 0);
  }
  if (typeof rawChapters === 'string') {
    const trimmed = rawChapters.trim();
    if (!trimmed) return [];
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (Array.isArray(parsed)) {
        return parsed
          .map((ch) => (typeof ch === 'string' ? ch.trim() : ''))
          .filter((ch) => ch.length > 0);
      }
    } catch {
      // Fallback: treat newline-separated string as chapter list
      return trimmed
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter((line) => line.length > 0);
    }
  }
  return [];
}

export function normalizeCurriculumList(raw: unknown): CurriculumMasterItem[] {
  if (!Array.isArray(raw)) return [];
  return raw
    .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
    .map((item, idx) => {
      const gradeNum = Number(item.grade_level);
      const grade: 7 | 8 | 9 = gradeNum === 8 ? 8 : gradeNum === 9 ? 9 : 7;
      const chapters = parseSafeChapters(item.chapters);
      return {
        id: typeof item.id === 'string' && item.id ? item.id : `cp-${idx + 1}`,
        subject_area: typeof item.subject_area === 'string' ? item.subject_area.trim() : '',
        grade_level: grade,
        semester: normalizeSemester(item.semester),
        elemen: typeof item.elemen === 'string' ? item.elemen.trim() : '',
        cp_text: typeof item.cp_text === 'string' ? item.cp_text.trim() : '',
        chapters,
        curriculum_edition: normalizeCurriculumEdition(item.curriculum_edition),
        updated_at: typeof item.updated_at === 'string' ? item.updated_at : undefined,
      };
    });
}

export function normalizeTeacherList(raw: unknown): TeacherAccount[] {
  if (!Array.isArray(raw)) return [];
  return raw
    .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
    .map((item, idx) => ({
      id: typeof item.id === 'string' && item.id ? item.id : `teacher-${idx + 1}`,
      username: typeof item.username === 'string' ? item.username.trim() : '',
      full_name: typeof item.full_name === 'string' ? item.full_name.trim() : '',
      nip_type: normalizeNipType(item.nip_type),
      nip: typeof item.nip === 'string' ? item.nip.trim() : '',
      subject_area: typeof item.subject_area === 'string' ? item.subject_area.trim() : '',
      school_name: typeof item.school_name === 'string' ? item.school_name.trim() : '',
      principal_name: typeof item.principal_name === 'string' ? item.principal_name.trim() : '',
      principal_nip_type: normalizeNipType(item.principal_nip_type),
      principal_nip: typeof item.principal_nip === 'string' ? item.principal_nip.trim() : '',
      quota_limit:
        typeof item.quota_limit === 'number' && Number.isFinite(item.quota_limit)
          ? Math.max(0, item.quota_limit)
          : 20,
      quota_used:
        typeof item.quota_used === 'number' && Number.isFinite(item.quota_used)
          ? Math.max(0, item.quota_used)
          : 0,
      expired_at:
        typeof item.expired_at === 'string' && item.expired_at.trim().length > 0
          ? item.expired_at.trim()
          : null,
      is_active: item.is_active !== false,
      created_at: typeof item.created_at === 'string' ? item.created_at : undefined,
    }));
}

export function normalizeUsageLogs(raw: unknown): UsageLogItem[] {
  if (!Array.isArray(raw)) return [];
  return raw
    .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
    .map((item, idx) => {
      const teacherName =
        (typeof item.teacher_name === 'string' && item.teacher_name) ||
        (typeof item.full_name === 'string' && item.full_name) ||
        '-';
      const schoolName =
        (typeof item.school_name === 'string' && item.school_name) || '-';
      const subjectArea =
        (typeof item.subject_area === 'string' && item.subject_area) || '-';
      const chapterTitle =
        (typeof item.chapter_title === 'string' && item.chapter_title) ||
        (typeof item.topic_title === 'string' && item.topic_title) ||
        '-';
      const topicTitle =
        typeof item.topic_title === 'string' && item.topic_title.trim().length > 0
          ? item.topic_title.trim()
          : undefined;
      const meetingNumber =
        typeof item.meeting_number === 'number' ? item.meeting_number : undefined;
      const totalMeetings =
        typeof item.total_meetings === 'number' ? item.total_meetings : undefined;
      const meetingInfo =
        typeof item.meeting_info === 'string' && item.meeting_info.trim().length > 0
          ? item.meeting_info.trim()
          : meetingNumber && totalMeetings
            ? `Pertemuan ${meetingNumber}/${totalMeetings}`
            : undefined;
      return {
        id: typeof item.id === 'string' && item.id ? item.id : `log-${idx + 1}`,
        created_at: typeof item.created_at === 'string' ? item.created_at : '',
        teacher_name: teacherName,
        school_name: schoolName,
        subject_area: subjectArea,
        chapter_title: chapterTitle,
        topic_title: topicTitle,
        meeting_info: meetingInfo,
        meeting_number: meetingNumber,
        total_meetings: totalMeetings,
        allocated_jp:
          typeof item.allocated_jp === 'number' && Number.isFinite(item.allocated_jp)
            ? item.allocated_jp
            : 2,
      };
    });
}

export function flattenChaptersForGrade(
  curriculum: CurriculumMasterItem[],
  gradeLevel: 7 | 8 | 9 | null,
  activeSemester?: SemesterType,
): SelectableChapterOption[] {
  if (!gradeLevel) return [];
  const options: SelectableChapterOption[] = [];

  for (const item of curriculum) {
    if (item.grade_level !== gradeLevel) continue;
    if (activeSemester && item.semester && item.semester !== activeSemester) continue;
    for (let idx = 0; idx < item.chapters.length; idx++) {
      const title = item.chapters[idx].trim();
      if (!title) continue;
      options.push({
        key: `${item.id}::${idx}::${title}`,
        curriculumId: item.id,
        chapterTitle: title,
        cpText: item.cp_text,
        elemen: item.elemen,
        gradeLevel: item.grade_level,
        semester: item.semester,
      });
    }
  }

  return options;
}

export function parseChapterLines(rawText: string, existing: string[] = []): string[] {
  const existingSet = new Set(existing.map((c) => c.trim().toLowerCase()));
  const next = [...existing];
  const lines = rawText
    .split(/\r?\n/)
    .map((line) => line.replace(/^\s*[-*•]?\s*(\d+[.)]\s*)?/, '').trim())
    .filter((line) => line.length > 0);

  for (const line of lines) {
    const key = line.toLowerCase();
    if (!existingSet.has(key)) {
      existingSet.add(key);
      next.push(line);
    }
  }
  return next;
}

export function rebalanceReadiness(
  current: ReadinessDistributionPct,
  changedKey: keyof ReadinessDistributionPct,
  rawValue: number,
): ReadinessDistributionPct {
  const clamped = Math.max(0, Math.min(100, Math.round(rawValue)));
  const remaining = 100 - clamped;
  const otherKeys = (
    ['needs_scaffolding', 'on_track', 'ready_for_challenge'] as const
  ).filter((k) => k !== changedKey);

  const [firstKey, secondKey] = otherKeys;
  const firstCurrent = current[firstKey];
  const secondCurrent = current[secondKey];
  const otherSum = firstCurrent + secondCurrent;

  let firstNext: number;
  let secondNext: number;

  if (otherSum === 0) {
    firstNext = Math.floor(remaining / 2);
    secondNext = remaining - firstNext;
  } else {
    firstNext = Math.round((firstCurrent / otherSum) * remaining);
    secondNext = remaining - firstNext;
  }

  return {
    ...current,
    [changedKey]: clamped,
    [firstKey]: firstNext,
    [secondKey]: secondNext,
  };
}

export function getDominantVibeLabel(vibe: DominantVibe): string {
  switch (vibe) {
    case 'aktif_mudah_terdistraksi':
      return 'Aktif & Mudah Terdistraksi';
    case 'pasif_butuh_pancingan':
      return 'Cenderung Pasif, Butuh Pancingan';
    case 'kolaboratif_mandiri':
      return 'Kolaboratif & Mandiri';
    case 'kompetitif_antusias':
      return 'Kompetitif & Antusias';
    default:
      return vibe;
  }
}

export function calculateTotalMinutes(allocatedJp: number, jpDurationMinutes: number): number {
  const safeJp = Number.isFinite(allocatedJp) ? Math.max(1, Math.round(allocatedJp)) : 1;
  const safeDur =
    Number.isFinite(jpDurationMinutes) && jpDurationMinutes > 0
      ? Math.round(jpDurationMinutes)
      : 40;
  return safeJp * safeDur;
}

export function sanitizeFilenameSegment(raw: string, fallback = 'Dokumen'): string {
  const cleaned = raw
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9\s_-]/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .slice(0, 40)
    .replace(/^_|_$/g, '');

  return cleaned || fallback;
}

export function buildSingleMeetingFilename(
  meeting: GeneratedMeetingResponse,
  fallbackIndex = 1,
): string {
  const num = meeting.metadata_sesi?.pertemuan_ke ?? fallbackIndex;
  const bab = sanitizeFilenameSegment(
    meeting.metadata_sesi?.bab || meeting.perangkat?.subtopik_pertemuan || 'Materi',
    'Materi',
  );
  const kelas = sanitizeFilenameSegment(meeting.metadata_sesi?.kelas || 'SMP', 'SMP');
  return `RPPM_Pertemuan_${num}_${bab}_${kelas}.docx`;
}

export function buildAllMeetingsFilename(meetings: GeneratedMeetingResponse[]): string {
  const count = Math.max(1, meetings.length);
  const first = meetings[0];
  const bab = sanitizeFilenameSegment(
    first?.metadata_sesi?.bab || first?.perangkat?.subtopik_pertemuan || 'Materi',
    'Materi',
  );
  const kelas = sanitizeFilenameSegment(first?.metadata_sesi?.kelas || 'SMP', 'SMP');
  return `Paket_RPPM_${count}_Pertemuan_${bab}_${kelas}.docx`;
}

export function buildFullChapterRppmFilename(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetings: GeneratedMeetingResponse[],
): string {
  const first = meetings[0];
  const isAnonymous = Boolean(
    rppmHeader?.identitas_terkunci?.is_anonymous ||
      first?.identitas_terkunci?.is_anonymous,
  );
  const bab = sanitizeFilenameSegment(
    rppmHeader?.metadata_bab?.bab ||
      first?.metadata_sesi?.bab ||
      first?.perangkat?.subtopik_pertemuan ||
      'Materi',
    'Materi',
  );

  if (isAnonymous) {
    const mapel = sanitizeFilenameSegment(
      rppmHeader?.identitas_terkunci?.subject_area ||
        first?.identitas_terkunci?.subject_area ||
        'Mapel',
      'Mapel',
    );
    const gradeNum = rppmHeader?.metadata_bab?.grade_level;
    const kelasSeg =
      gradeNum === 7 || gradeNum === 8 || gradeNum === 9
        ? `Kelas_${gradeNum}`
        : sanitizeFilenameSegment(
            rppmHeader?.metadata_bab?.kelas || first?.metadata_sesi?.kelas || 'SMP',
            'SMP',
          );
    return `RPPM_1_Bab_${mapel}_${bab}_${kelasSeg}.docx`;
  }

  const kelas = sanitizeFilenameSegment(
    rppmHeader?.metadata_bab?.kelas || first?.metadata_sesi?.kelas || 'SMP',
    'SMP',
  );
  return `RPPM_1_Bab_${bab}_${kelas}.docx`;
}

export function buildLkmOnlyFilename(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetings: GeneratedMeetingResponse[],
): string {
  const first = meetings[0];
  const isAnonymous = Boolean(
    rppmHeader?.identitas_terkunci?.is_anonymous ||
      first?.identitas_terkunci?.is_anonymous,
  );
  const bab = sanitizeFilenameSegment(
    rppmHeader?.metadata_bab?.bab ||
      first?.metadata_sesi?.bab ||
      first?.perangkat?.subtopik_pertemuan ||
      'Materi',
    'Materi',
  );

  if (isAnonymous) {
    const mapel = sanitizeFilenameSegment(
      rppmHeader?.identitas_terkunci?.subject_area ||
        first?.identitas_terkunci?.subject_area ||
        'Mapel',
      'Mapel',
    );
    const gradeNum = rppmHeader?.metadata_bab?.grade_level;
    const kelasSeg =
      gradeNum === 7 || gradeNum === 8 || gradeNum === 9
        ? `Kelas_${gradeNum}`
        : sanitizeFilenameSegment(
            rppmHeader?.metadata_bab?.kelas || first?.metadata_sesi?.kelas || 'SMP',
            'SMP',
          );
    return `Lampiran_LKM_${mapel}_${bab}_${kelasSeg}.docx`;
  }

  const kelas = sanitizeFilenameSegment(
    rppmHeader?.metadata_bab?.kelas || first?.metadata_sesi?.kelas || 'SMP',
    'SMP',
  );
  return `Lampiran_LKM_${bab}_${kelas}.docx`;
}

export function mergeSavedClassroom(
  existing: Classroom[],
  payload: ClassroomPayload,
  response: SaveClassroomResponse,
): Classroom[] {
  if (Array.isArray(response.classrooms)) {
    return response.classrooms.map((c) => normalizeClassroom(c));
  }

  const saved = normalizeClassroom({
    ...payload,
    ...(response.classroom ?? {}),
    id: response.classroom?.id ?? response.id ?? payload.id ?? `rombel-${Date.now()}`,
  });

  const idx = existing.findIndex((c) => c.id === saved.id);
  if (idx >= 0) {
    const next = [...existing];
    next[idx] = saved;
    return next;
  }
  return [...existing, saved];
}

export function formatExpiredDate(expiredAt: string | null | undefined): string {
  if (!expiredAt || !expiredAt.trim()) return 'Selamanya';
  const d = new Date(expiredAt);
  if (Number.isNaN(d.getTime())) return expiredAt;
  return new Intl.DateTimeFormat('id-ID', {
    day: 'numeric',
    month: 'short',
    year: 'numeric',
  }).format(d);
}

export function formatLogTimestamp(iso: string | undefined): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return new Intl.DateTimeFormat('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  }).format(d);
}

export const REGION_TYPE_OPTIONS = [
  {
    value: 'perkotaan' as const,
    label: 'Perkotaan',
    description: 'Lingkungan padat dengan akses fasilitas umum, perdagangan, dan transportasi kota.',
  },
  {
    value: 'pesisir' as const,
    label: 'Pesisir / Bahari',
    description: 'Dekat laut, pelabuhan, perikanan, tambak, atau ekonomi kelautan.',
  },
  {
    value: 'agraris' as const,
    label: 'Agraris / Perdesaan',
    description: 'Dikelilingi pertanian, perkebunan, peternakan, dan kehidupan desa.',
  },
  {
    value: 'industri' as const,
    label: 'Kawasan Industri',
    description: 'Dekat pabrik, pergudangan, sentra produksi, atau permukiman pekerja.',
  },
  {
    value: 'pinggiran' as const,
    label: 'Pinggiran Kota (Suburban)',
    description: 'Area transisi antara permukiman kota dan lingkungan semi-perdesaan.',
  },
];

export const QUICK_CONTEXT_TAGS = [
  { value: 'pasar_tradisional', label: 'Pasar Tradisional' },
  { value: 'umkm_lokal', label: 'UMKM Lokal' },
  { value: 'pertanian', label: 'Pertanian & Perkebunan' },
  { value: 'pesisir_perikanan', label: 'Pesisir & Perikanan' },
  { value: 'kawasan_industri', label: 'Kawasan Industri' },
  { value: 'budaya_lokal', label: 'Budaya & Kearifan Lokal' },
];

export const PROJECTOR_OPTIONS = [
  {
    value: 'available' as const,
    label: 'Tersedia di Kelas',
    hint: 'Proyektor/TV siap digunakan kapan saja di ruang kelas.',
  },
  {
    value: 'shared_limited' as const,
    label: 'Terbatas / Bergantian',
    hint: 'Jumlah unit terbatas dan harus meminjam atau bergantian.',
  },
  {
    value: 'none' as const,
    label: 'Tidak Tersedia',
    hint: 'Pembelajaran mengandalkan papan tulis dan media cetak/fisik.',
  },
];

export const INTERNET_OPTIONS = [
  {
    value: 'stable' as const,
    label: 'Stabil',
    hint: 'Koneksi Wi-Fi/seluler lancar untuk menampilkan media daring.',
  },
  {
    value: 'unstable' as const,
    label: 'Kurang Stabil',
    hint: 'Sinyal kadang putus; aktivitas inti perlu aman dijalankan luring.',
  },
  {
    value: 'none' as const,
    label: 'Tidak Ada',
    hint: 'Ruang kelas tidak memiliki akses internet.',
  },
];

export const DEVICE_POLICY_OPTIONS = [
  {
    value: 'allowed' as const,
    label: 'Diperbolehkan untuk Belajar',
    hint: 'Murid boleh memakai gawai/HP secara terarah saat kegiatan kelas.',
  },
  {
    value: 'limited' as const,
    label: 'Terbatas / Izin Khusus',
    hint: 'Hanya digunakan pada sesi tertentu atau perwakilan kelompok.',
  },
  {
    value: 'banned' as const,
    label: 'Dilarang di Kelas',
    hint: 'Murid tidak membawa atau tidak diizinkan memakai HP di sekolah.',
  },
];

export const DOMINANT_VIBE_OPTIONS: Array<{
  value: DominantVibe;
  label: string;
  description: string;
}> = [
  {
    value: 'aktif_mudah_terdistraksi',
    label: 'Aktif & Mudah Terdistraksi',
    description: 'Murid berenergi tinggi; butuh transisi cepat dan aktivitas konkret bertahap.',
  },
  {
    value: 'pasif_butuh_pancingan',
    label: 'Cenderung Pasif, Butuh Pancingan',
    description: 'Murid perlu pertanyaan pemantik hangat dan diskusi berpasangan sebelum tampil.',
  },
  {
    value: 'kolaboratif_mandiri',
    label: 'Kolaboratif & Mandiri',
    description: 'Murid terbiasa bekerja kelompok dengan arahan singkat dan target jelas.',
  },
  {
    value: 'kompetitif_antusias',
    label: 'Kompetitif & Antusias',
    description: 'Murid termotivasi oleh tantangan terbuka, kuis singkat, dan presentasi karya.',
  },
];

export const SPECIAL_NEEDS_SUGGESTIONS: readonly string[] = [
  'Instruksi tertulis singkat dan bertahap dengan huruf lebih besar',
  'Tambahan waktu pengerjaan LKM & asesmen bagi murid yang membutuhkan',
  'Tempat duduk di barisan depan dekat guru dan papan tulis',
  'Pendampingan teman sebaya (peer buddy) saat kerja kelompok',
];

export function normalizeCustomTag(raw: string): string {
  return raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9\s_-]/g, '')
    .replace(/\s+/g, '_')
    .slice(0, 40);
}

export function formatContextTagLabel(tag: string): string {
  const quick = QUICK_CONTEXT_TAGS.find((t) => t.value === tag);
  if (quick) return quick.label;
  return tag
    .split('_')
    .filter(Boolean)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1))
    .join(' ');
}

export function getReadinessTotal(pct: ReadinessDistributionPct): number {
  return (
    Math.round(pct.needs_scaffolding || 0) +
    Math.round(pct.on_track || 0) +
    Math.round(pct.ready_for_challenge || 0)
  );
}

export function isReadinessValid(pct: ReadinessDistributionPct): boolean {
  return (
    pct.needs_scaffolding >= 0 &&
    pct.on_track >= 0 &&
    pct.ready_for_challenge >= 0 &&
    getReadinessTotal(pct) === 100
  );
}

export function balanceReadinessTo100(
  pct: ReadinessDistributionPct,
): ReadinessDistributionPct {
  const a = Math.max(0, Math.round(pct.needs_scaffolding || 0));
  const b = Math.max(0, Math.round(pct.on_track || 0));
  const c = Math.max(0, Math.round(pct.ready_for_challenge || 0));
  const total = a + b + c;
  if (total === 0) {
    return { needs_scaffolding: 30, on_track: 50, ready_for_challenge: 20 };
  }
  const scaledA = Math.round((a / total) * 100);
  const scaledB = Math.round((b / total) * 100);
  const scaledC = Math.max(0, 100 - scaledA - scaledB);
  const diff = 100 - (scaledA + scaledB + scaledC);
  return {
    needs_scaffolding: scaledA,
    on_track: scaledB + diff,
    ready_for_challenge: scaledC,
  };
}

export type JpPatternType = 'custom' | 'even' | '3_2' | '2_3' | 'uniform_2' | 'uniform_3';

export function clampJp(value: number): number {
  if (!Number.isFinite(value)) return 2;
  return Math.max(1, Math.min(12, Math.round(value)));
}

export function applyJpPattern(
  count: number,
  pattern: Exclude<JpPatternType, 'custom' | 'even'>,
): number[] {
  const safeCount = Math.max(1, Math.min(10, Math.round(count) || 1));
  return Array.from({ length: safeCount }, (_, idx) => {
    switch (pattern) {
      case '3_2':
        return idx % 2 === 0 ? 3 : 2;
      case '2_3':
        return idx % 2 === 0 ? 2 : 3;
      case 'uniform_3':
        return 3;
      case 'uniform_2':
      default:
        return 2;
    }
  });
}

export function resizeJpPerMeeting(
  current: number[],
  nextCount: number,
  activePattern: JpPatternType = 'custom',
): number[] {
  const safeCount = Math.max(1, Math.min(10, Math.round(nextCount) || 1));
  const sanitizedCurrent =
    current.length > 0 ? current.map((v) => clampJp(v)) : [2];

  if (safeCount <= sanitizedCurrent.length) {
    return sanitizedCurrent.slice(0, safeCount);
  }

  const next = [...sanitizedCurrent];
  for (let idx = sanitizedCurrent.length; idx < safeCount; idx++) {
    let fillVal: number;
    if (activePattern === '3_2') {
      fillVal = idx % 2 === 0 ? 3 : 2;
    } else if (activePattern === '2_3') {
      fillVal = idx % 2 === 0 ? 2 : 3;
    } else if (activePattern === 'uniform_3') {
      fillVal = 3;
    } else if (activePattern === 'uniform_2') {
      fillVal = 2;
    } else {
      fillVal = sanitizedCurrent[sanitizedCurrent.length - 1] ?? 2;
    }
    next.push(clampJp(fillVal));
  }
  return next;
}

export function sumJpPerMeeting(jpList: number[]): number {
  return jpList.reduce((acc, v) => acc + clampJp(v), 0);
}

export function extractMeetingJp(meeting: GeneratedMeetingResponse): number | null {
  const direct = meeting.metadata_sesi?.allocated_jp;
  if (typeof direct === 'number' && Number.isFinite(direct) && direct >= 1) {
    return Math.round(direct);
  }
  const text = meeting.metadata_sesi?.alokasi_waktu ?? '';
  const match = text.match(/(\d+)\s*JP/i);
  if (match) {
    const parsed = Number(match[1]);
    if (Number.isFinite(parsed) && parsed >= 1) {
      return Math.round(parsed);
    }
  }
  return null;
}

export interface NormalizedMiskonsepsi {
  miskonsepsi: string;
  cara_meluruskan?: string;
}

export function normalizeMiskonsepsiItem(item: unknown): NormalizedMiskonsepsi | null {
  if (typeof item === 'string') {
    const trimmed = item.trim();
    return trimmed ? { miskonsepsi: trimmed } : null;
  }
  if (item && typeof item === 'object' && !Array.isArray(item)) {
    const obj = item as Record<string, unknown>;
    const miskonsepsi = toDisplayText(
      obj.miskonsepsi ?? obj.kesalahan ?? obj.masalah ?? obj.poin ?? '',
      '',
    );
    const caraMeluruskan = toDisplayText(
      obj.cara_meluruskan ?? obj.solusi ?? obj.penanganan ?? obj.tindakan ?? '',
      '',
    );
    if (miskonsepsi || caraMeluruskan) {
      return {
        miskonsepsi: miskonsepsi || caraMeluruskan,
        cara_meluruskan: miskonsepsi && caraMeluruskan ? caraMeluruskan : undefined,
      };
    }
    const fallback = toDisplayText(obj, '');
    return fallback ? { miskonsepsi: fallback } : null;
  }
  return null;
}

export function toDisplayText(value: unknown, fallback = ''): string {
  if (typeof value === 'string') {
    const trimmed = value.trim();
    return trimmed.length > 0 ? trimmed : fallback;
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    return String(value);
  }
  if (typeof value === 'boolean') {
    return value ? 'Ya' : 'Tidak';
  }
  if (Array.isArray(value)) {
    const joined = value
      .map((item) => toDisplayText(item, ''))
      .filter((s) => s.length > 0)
      .join('; ');
    return joined.length > 0 ? joined : fallback;
  }
  if (value && typeof value === 'object') {
    const obj = value as Record<string, unknown>;
    if ('miskonsepsi' in obj || 'cara_meluruskan' in obj) {
      const m = toDisplayText(obj.miskonsepsi, '');
      const c = toDisplayText(obj.cara_meluruskan, '');
      if (m && c) return `${m} — Cara meluruskan: ${c}`;
      return m || c || fallback;
    }
    const parts = Object.entries(obj)
      .map(([k, v]) => {
        const text = toDisplayText(v, '');
        if (!text) return '';
        const label = k
          .replace(/_/g, ' ')
          .replace(/\b\w/g, (ch) => ch.toUpperCase());
        return `${label}: ${text}`;
      })
      .filter((s) => s.length > 0);
    return parts.length > 0 ? parts.join(' · ') : fallback;
  }
  return fallback;
}

export function toDisplayList(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value
      .map((item) => toDisplayText(item, ''))
      .filter((item) => item.length > 0);
  }
  const single = toDisplayText(value, '');
  return single ? [single] : [];
}

/**
 * Strips redundant leading numbering/bullets (e.g., "1. ", "2) ", "• ", "- ")
 * so numbered/bullet lists never show doubled prefixes like "1. 1. ...",
 * and removes stray LaTeX "$" symbols.
 */
export function cleanItem(text: unknown): string {
  const raw = toDisplayText(text, '');
  if (!raw) return '';
  return raw
    .replace(/\$/g, '')
    .replace(/^\s*(\d+[\.\)]\s*|[•\-*]\s*)+/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/**
 * Converts an array of strings/objects OR a newline-separated single string
 * into a clean, non-empty array of strings using cleanItem().
 */
export function toStringList(val: unknown): string[] {
  if (Array.isArray(val)) {
    const out: string[] = [];
    for (const entry of val) {
      if (typeof entry === 'string') {
        const lines = entry.split(/\r?\n/);
        for (const line of lines) {
          const cleaned = cleanItem(line);
          if (cleaned) out.push(cleaned);
        }
      } else {
        const cleaned = cleanItem(entry);
        if (cleaned) out.push(cleaned);
      }
    }
    return out;
  }

  if (typeof val === 'string') {
    return val
      .split(/\r?\n/)
      .map((line) => cleanItem(line))
      .filter((line) => line.length > 0);
  }

  if (val && typeof val === 'object') {
    const cleaned = cleanItem(val);
    return cleaned ? [cleaned] : [];
  }

  return [];
}

/**
 * Extracts LKM task/question items reliably from `lembar_kerja_murid`,
 * supporting string[], structured objects, multiline or inline numbered strings,
 * and common fallback keys so LKM Tugas dan Pertanyaan never prints blank "-".
 */
export function extractLkmTasks(lkm: unknown): string[] {
  if (!lkm || typeof lkm !== 'object') return [];
  const obj = lkm as Record<string, unknown>;
  const rawCandidate =
    obj.tugas_dan_pertanyaan ??
    obj.daftar_tugas ??
    obj.daftar_pertanyaan ??
    obj.pertanyaan ??
    obj.tugas ??
    obj.aktivitas_inti ??
    obj.langkah_kerja ??
    obj.soal;

  if (rawCandidate == null) return [];

  const splitInlineNumbered = (text: string): string[] => {
    const normalized = text.replace(/\r\n/g, '\n').trim();
    if (!normalized) return [];
    if (normalized.includes('\n')) {
      return normalized
        .split(/\r?\n/)
        .map((line) => cleanItem(line))
        .filter(Boolean);
    }
    // Split inline numbered lists like "1. First question 2. Second question 3. Third"
    const parts = normalized.split(/(?:^|\s+)(?=\d+[.)]\s+)/g);
    const cleaned = parts.map((p) => cleanItem(p)).filter(Boolean);
    return cleaned.length > 0 ? cleaned : [cleanItem(normalized)].filter(Boolean);
  };

  if (Array.isArray(rawCandidate)) {
    const out: string[] = [];
    for (const entry of rawCandidate) {
      if (typeof entry === 'string') {
        out.push(...splitInlineNumbered(entry));
      } else if (entry && typeof entry === 'object') {
        const rec = entry as Record<string, unknown>;
        const primary =
          rec.pertanyaan ??
          rec.tugas ??
          rec.instruksi ??
          rec.soal ??
          rec.teks ??
          rec.deskripsi ??
          rec.aktivitas;
        const cleaned = cleanItem(primary ?? entry);
        if (cleaned) out.push(cleaned);
      } else {
        const cleaned = cleanItem(entry);
        if (cleaned) out.push(cleaned);
      }
    }
    return out;
  }

  if (typeof rawCandidate === 'string') {
    return splitInlineNumbered(rawCandidate);
  }

  return toStringList(rawCandidate);
}

export const GANJIL_MONTHS: readonly string[] = [
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

export const GENAP_MONTHS: readonly string[] = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
];

export function stripLatexDollar(value: unknown, fallback = ''): string {
  const cleaned = toDisplayText(value, '').replace(/\$/g, '').trim();
  return cleaned.length > 0 ? cleaned : fallback;
}

export function safeNumber(value: unknown, fallback = 0): number {
  const n = typeof value === 'number' ? value : Number(value);
  return Number.isFinite(n) && n >= 0 ? Math.round(n) : fallback;
}

/**
 * Case-insensitive month lookup returning exactly 4 numeric week slots [m1, m2, m3, m4].
 * Never throws or returns undefined.
 */
export function getWeeksArray(
  distribusiBulan: Record<string, unknown> | null | undefined,
  namaBulan: string,
): [number, number, number, number] {
  if (!distribusiBulan || typeof distribusiBulan !== 'object') {
    return [0, 0, 0, 0];
  }
  const target = namaBulan.trim().toLowerCase();
  let matched: unknown = undefined;

  for (const [key, val] of Object.entries(distribusiBulan)) {
    if (key.trim().toLowerCase() === target) {
      matched = val;
      break;
    }
  }

  if (!Array.isArray(matched)) {
    return [0, 0, 0, 0];
  }

  return [
    safeNumber(matched[0], 0),
    safeNumber(matched[1], 0),
    safeNumber(matched[2], 0),
    safeNumber(matched[3], 0),
  ];
}

export function getPromesRowJp(row: PromesRowItem, months: readonly string[]): number {
  const explicit = safeNumber(row?.alokasi_jp, 0);
  if (explicit > 0) return explicit;
  let sum = 0;
  for (const month of months) {
    const weeks = getWeeksArray(row?.distribusi_bulan, month);
    sum += weeks[0] + weeks[1] + weeks[2] + weeks[3];
  }
  return sum;
}

export interface AnnualTotalsSummary {
  atpTotalJp: number;
  protaGanjilJp: number;
  protaGenapJp: number;
  protaTotalJp: number;
  promesGanjilTotalJp: number;
  promesGenapTotalJp: number;
  promesGanjilWeekTotals: number[];
  promesGenapWeekTotals: number[];
}

export function computeAnnualTotals(
  dokumen: AnnualPlanDokumen | null | undefined,
): AnnualTotalsSummary {
  const atpRows = Array.isArray(dokumen?.pemetaan_atp) ? dokumen.pemetaan_atp : [];
  const protaRows = Array.isArray(dokumen?.prota) ? dokumen.prota : [];
  const ganjilMonths =
    Array.isArray(dokumen?.promes_ganjil?.bulan) && dokumen.promes_ganjil.bulan.length === 6
      ? dokumen.promes_ganjil.bulan
      : [...GANJIL_MONTHS];
  const genapMonths =
    Array.isArray(dokumen?.promes_genap?.bulan) && dokumen.promes_genap.bulan.length === 6
      ? dokumen.promes_genap.bulan
      : [...GENAP_MONTHS];
  const promesGanjilRows = Array.isArray(dokumen?.promes_ganjil?.baris)
    ? dokumen.promes_ganjil.baris
    : [];
  const promesGenapRows = Array.isArray(dokumen?.promes_genap?.baris)
    ? dokumen.promes_genap.baris
    : [];

  const atpTotalJp = atpRows.reduce((acc, row) => acc + safeNumber(row?.alokasi_jp, 0), 0);

  let protaGanjilJp = 0;
  let protaGenapJp = 0;
  for (const row of protaRows) {
    const jp = safeNumber(row?.alokasi_jp, 0);
    const sem = stripLatexDollar(row?.semester, '').toLowerCase();
    if (sem.includes('genap')) {
      protaGenapJp += jp;
    } else {
      protaGanjilJp += jp;
    }
  }

  const promesGanjilWeekTotals = Array.from({ length: ganjilMonths.length * 4 }, () => 0);
  let promesGanjilTotalJp = 0;
  for (const row of promesGanjilRows) {
    promesGanjilTotalJp += getPromesRowJp(row, ganjilMonths);
    ganjilMonths.forEach((m, mIdx) => {
      const weeks = getWeeksArray(row?.distribusi_bulan, m);
      for (let w = 0; w < 4; w++) {
        promesGanjilWeekTotals[mIdx * 4 + w] += weeks[w];
      }
    });
  }

  const promesGenapWeekTotals = Array.from({ length: genapMonths.length * 4 }, () => 0);
  let promesGenapTotalJp = 0;
  for (const row of promesGenapRows) {
    promesGenapTotalJp += getPromesRowJp(row, genapMonths);
    genapMonths.forEach((m, mIdx) => {
      const weeks = getWeeksArray(row?.distribusi_bulan, m);
      for (let w = 0; w < 4; w++) {
        promesGenapWeekTotals[mIdx * 4 + w] += weeks[w];
      }
    });
  }

  return {
    atpTotalJp,
    protaGanjilJp,
    protaGenapJp,
    protaTotalJp: protaGanjilJp + protaGenapJp,
    promesGanjilTotalJp,
    promesGenapTotalJp,
    promesGanjilWeekTotals,
    promesGenapWeekTotals,
  };
}

export function buildAnnualExcelFilename(data: GenerateAnnualPlanResponse): string {
  const mapel = sanitizeFilenameSegment(data.identitas_terkunci?.subject_area || 'Mapel', 'Mapel');
  const grade = safeNumber(data.metadata_tahunan?.grade_level, 7) || 7;
  const rawTa = (data.metadata_tahunan?.tahun_ajaran || data.app_settings?.academic_year || '2026_2027')
    .replace(/[\/\\]+/g, '_');
  const taClean = sanitizeFilenameSegment(rawTa, '2026_2027');
  return `Administrasi_Tahunan_${mapel}_Kelas_${grade}_${taClean}.xlsx`;
}

export function buildAnnualWordFilename(data: GenerateAnnualPlanResponse): string {
  const mapel = sanitizeFilenameSegment(data.identitas_terkunci?.subject_area || 'Mapel', 'Mapel');
  const grade = safeNumber(data.metadata_tahunan?.grade_level, 7) || 7;
  return `Paket_CP_TP_ATP_Prota_Promes_${mapel}_Kelas_${grade}.docx`;
}

/* ============================================================================
 * SINKRONISASI RUJUKAN CP–TP–ATP (PROTA/ATP) -> BUAT RPPM & LKM
 * ============================================================================ */

export function normalizeChapterText(raw: string): string {
  return stripLatexDollar(raw, '')
    .replace(/\s*\([^)]*\)\s*$/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

export function stripChapterPrefix(raw: string): string {
  const norm = normalizeChapterText(raw);
  return norm
    .replace(
      /^(?:bab|tema|chapter|wulangan|topik)\s+(?:[0-9]+|[ivxlcdm]+)\s*[:.\-–—]?\s*/i,
      '',
    )
    .trim();
}

function chaptersMatch(a: string, b: string): number {
  const normA = normalizeChapterText(a);
  const normB = normalizeChapterText(b);
  if (!normA || !normB) return 0;
  if (normA === normB) return 3;

  const stripA = stripChapterPrefix(normA);
  const stripB = stripChapterPrefix(normB);
  if (stripA && stripB && stripA === stripB) return 2;

  if (
    (stripA && stripB && (stripA.includes(stripB) || stripB.includes(stripA))) ||
    normA.includes(normB) ||
    normB.includes(normA)
  ) {
    return 1;
  }
  return 0;
}

export function isExamOnlyProtaRow(babTitle: string): boolean {
  const norm = stripLatexDollar(babTitle, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return true;
  // Never exclude entries that explicitly begin with Bab/Tema/Chapter/Wulangan/Topik N
  if (/^(?:bab|tema|chapter|wulangan|topik)\s+(?:[0-9]+|[ivxlcdm]+)\b/i.test(norm)) {
    return false;
  }
  if (/\b(?:sts|sas|sat|uts|uas|pts|pas|pat|asaj|asat|psaj)\b/i.test(norm)) {
    return true;
  }
  if (
    /^(?:asesmen|sumatif|penilaian|ujian|evaluasi)\s+(?:tengah|akhir|semester|tahun|sekolah|bersama)/i.test(
      norm,
    )
  ) {
    return true;
  }
  if (/^(?:cadangan|remedial|pengayaan\s*\/?\s*remedial|mpls|libur)/i.test(norm)) {
    return true;
  }
  return false;
}

export function extractAnnualGradeRef(
  data: GenerateAnnualPlanResponse,
): AnnualGradeRef {
  const meta = data.metadata_tahunan;
  const protaRows = Array.isArray(data.dokumen?.prota) ? data.dokumen.prota : [];
  const atpRows = Array.isArray(data.dokumen?.pemetaan_atp)
    ? data.dokumen.pemetaan_atp
    : [];

  const chapters: AnnualChapterRef[] = [];

  for (const row of protaRows) {
    const bab = stripLatexDollar(row?.bab, '').trim();
    if (!bab || isExamOnlyProtaRow(bab)) continue;

    const semester = normalizeSemester(row?.semester);
    const matchingAtp = atpRows.filter((atp) => {
      const atpBab = stripLatexDollar(atp?.bab, '').trim();
      if (!atpBab) return false;
      return chaptersMatch(bab, atpBab) > 0;
    });

    const seenTp = new Set<string>();
    const tpList: string[] = [];
    for (const atp of matchingAtp) {
      const tp = cleanItem(atp?.tujuan_pembelajaran);
      if (!tp) continue;
      const key = tp.toLowerCase();
      if (!seenTp.has(key)) {
        seenTp.add(key);
        tpList.push(tp);
      }
    }

    const explicitJp = safeNumber(row?.alokasi_jp, 0);
    const fallbackJp = matchingAtp.reduce(
      (sum, atp) => sum + safeNumber(atp?.alokasi_jp, 0),
      0,
    );
    const totalJp = explicitJp > 0 ? explicitJp : fallbackJp;
    if (totalJp <= 0) continue;

    chapters.push({
      bab,
      semester,
      total_jp: totalJp,
      tp_list: tpList,
    });
  }

  return {
    grade_level: safeNumber(meta?.grade_level, 7) || 7,
    tahun_ajaran:
      stripLatexDollar(meta?.tahun_ajaran, '') ||
      stripLatexDollar(data.app_settings?.academic_year, '') ||
      '2026/2027',
    jp_per_week: Math.max(1, Math.min(12, safeNumber(meta?.jp_per_minggu, 4) || 4)),
    updated_at: new Date().toISOString(),
    chapters,
  };
}

export interface MatchedChapterRef {
  bab: string;
  semester: SemesterType;
  total_jp: number;
  jp_per_week: number;
  tp_list: string[];
  tahun_ajaran: string;
}

export function findChapterRef(
  gradeLevel: number | null | undefined,
  chapterTitle: string | null | undefined,
  schoolProfile: SchoolProfile | null | undefined,
): MatchedChapterRef | null {
  if (!gradeLevel || !chapterTitle || !schoolProfile?.annual_plan_refs) {
    return null;
  }
  const gradeRef = schoolProfile.annual_plan_refs[String(gradeLevel)];
  if (!gradeRef || !Array.isArray(gradeRef.chapters) || gradeRef.chapters.length === 0) {
    return null;
  }

  const targetNorm = normalizeChapterText(chapterTitle);
  if (!targetNorm) return null;

  let bestScore = 0;
  let bestMatch: AnnualChapterRef | null = null;

  for (const ch of gradeRef.chapters) {
    const score = chaptersMatch(chapterTitle, ch.bab);
    if (score > bestScore) {
      bestScore = score;
      bestMatch = ch;
      if (score === 3) break;
    }
  }

  if (!bestMatch || bestScore === 0) return null;

  return {
    bab: bestMatch.bab,
    semester: bestMatch.semester,
    total_jp: bestMatch.total_jp,
    jp_per_week: gradeRef.jp_per_week || 2,
    tp_list: Array.isArray(bestMatch.tp_list) ? bestMatch.tp_list : [],
    tahun_ajaran: gradeRef.tahun_ajaran || '2026/2027',
  };
}

export interface ChapterTargetJpPrediction {
  total_jp: number;
  weeks: number;
  total_chapters: number;
  learning_weeks: number;
  source: 'prediksi_master';
}

export function predictChapterTargetJP(
  gradeLevel: number | null | undefined,
  chapterTitle: string | null | undefined,
  curriculumList: CurriculumMasterItem[] | null | undefined,
  activeSemester: SemesterType | string | null | undefined,
  jpPerWeek: number | null | undefined,
): ChapterTargetJpPrediction {
  const numericJp = Number(jpPerWeek);
  const baseJp = Math.max(
    1,
    Number.isFinite(numericJp) && numericJp > 0 ? Math.round(numericJp) : 4,
  );
  const normalizedSemester = normalizeSemester(activeSemester);
  const learningWeeks = normalizedSemester === 'Genap' ? 14 : 16;

  const list = Array.isArray(curriculumList) ? curriculumList : [];
  const gradeItems = list.filter((item) => item.grade_level === gradeLevel);
  const semesterFilteredItems = activeSemester
    ? gradeItems.filter(
        (item) => !item.semester || normalizeSemester(item.semester) === normalizedSemester,
      )
    : gradeItems;
  const relevantItems =
    semesterFilteredItems.length > 0 ? semesterFilteredItems : gradeItems;

  const allChapters: string[] = [];
  for (const item of relevantItems) {
    const chs = parseSafeChapters(item.chapters);
    for (const ch of chs) {
      if (ch.trim().length > 0) {
        allChapters.push(ch.trim());
      }
    }
  }

  const totalChapters = Math.max(1, allChapters.length);

  let chapterIndex = 0;
  if (chapterTitle && allChapters.length > 0) {
    let bestScore = 0;
    let bestIdx = -1;
    for (let i = 0; i < allChapters.length; i++) {
      const score = chaptersMatch(chapterTitle, allChapters[i]);
      if (score > bestScore) {
        bestScore = score;
        bestIdx = i;
        if (score === 3) break;
      }
    }
    chapterIndex = bestIdx >= 0 ? bestIdx : 0;
  }

  const baseWeeks = Math.max(1, Math.floor(learningWeeks / totalChapters));
  const remainder = learningWeeks % totalChapters;
  const weeksForThisChapter =
    totalChapters > learningWeeks
      ? 1
      : baseWeeks + (chapterIndex < remainder ? 1 : 0);

  const predictedJP = Math.max(baseJp, weeksForThisChapter * baseJp);

  return {
    total_jp: predictedJP,
    weeks: weeksForThisChapter,
    total_chapters: totalChapters,
    learning_weeks: learningWeeks,
    source: 'prediksi_master',
  };
}

export function computeRecommendedMeetings(
  totalJp: number,
  jpPerWeek: number,
): number {
  const safeTotal = Math.max(1, Math.round(totalJp) || 1);
  const divisor = Math.max(1, Math.round(jpPerWeek) || 2);
  return Math.max(1, Math.min(10, Math.ceil(safeTotal / divisor)));
}

export function distributeJpToMeetings(
  totalJp: number,
  meetingCount?: number,
  preferredPattern?: 'even' | '3+2' | '2+3',
): number[] {
  const safeTotal = Math.max(1, Math.round(totalJp) || 1);

  // Pattern-based alternating 3+2 or 2+3 distribution
  if (preferredPattern === '3+2' || preferredPattern === '2+3') {
    const first = preferredPattern === '3+2' ? 3 : 2;
    const second = preferredPattern === '3+2' ? 2 : 3;

    // Auto-calculate meeting count (max 10) to match/approach totalJp
    if (meetingCount === undefined || meetingCount <= 0) {
      const result: number[] = [];
      let remaining = safeTotal;
      while (remaining > 0 && result.length < 10) {
        const slot = result.length % 2 === 0 ? first : second;
        if (remaining >= slot) {
          result.push(slot);
          remaining -= slot;
        } else {
          result.push(clampJp(remaining));
          remaining = 0;
        }
      }
      return result.length > 0 ? result : [first];
    }

    // Explicit meetingCount with preferred alternating pattern
    const safeCount = Math.max(1, Math.min(10, Math.round(meetingCount)));
    const result = Array.from({ length: safeCount }, (_, idx) =>
      idx % 2 === 0 ? first : second,
    );
    const currentSum = result.reduce((a, b) => a + b, 0);
    if (
      currentSum !== safeTotal &&
      safeTotal >= safeCount &&
      safeTotal <= safeCount * 12
    ) {
      let diff = safeTotal - currentSum;
      for (let i = safeCount - 1; i >= 0 && diff !== 0; i--) {
        if (diff > 0) {
          const add = Math.min(diff, 12 - result[i]);
          result[i] += add;
          diff -= add;
        } else {
          const sub = Math.min(-diff, result[i] - 1);
          result[i] -= sub;
          diff += sub;
        }
      }
    }
    return result;
  }

  // Proportional distribution into exact meetingCount slots (1..12 JP per slot)
  // Uses ceil-first allocation so e.g. 25/5 -> [5,5,5,5,5] and 18/5 -> [4,4,4,4,2]
  const safeCount = Math.max(1, Math.min(10, Math.round(meetingCount || 1)));

  if (safeTotal <= safeCount) {
    return Array.from({ length: safeCount }, () => 1);
  }
  if (safeTotal >= safeCount * 12) {
    return Array.from({ length: safeCount }, () => 12);
  }

  const base = Math.min(12, Math.ceil(safeTotal / safeCount));
  const result: number[] = [];
  let remaining = safeTotal;

  for (let i = 0; i < safeCount; i++) {
    const slotsLeftAfter = safeCount - 1 - i;
    if (slotsLeftAfter === 0) {
      result.push(clampJp(remaining));
    } else if (remaining - base >= slotsLeftAfter) {
      result.push(base);
      remaining -= base;
    } else {
      const adjusted = Math.max(
        1,
        Math.min(12, Math.ceil(remaining / (slotsLeftAfter + 1))),
      );
      result.push(adjusted);
      remaining -= adjusted;
    }
  }

  return result;
}

/* ============================================================================
 * ASSESSMENT & KISI-KISI BAB HELPERS (30% LOTS · 40% MOTS · 30% HOTS)
 * ============================================================================ */

export const ASSESSMENT_TYPE_OPTIONS: readonly AssessmentType[] = [
  'Asesmen Sumatif Lingkup Materi (Akhir Bab)',
  'Asesmen Formatif Bab',
  'Latihan Pemantapan Analisis Bab',
];

export interface AssessmentPreset {
  id: string;
  label: string;
  pgCount: number;
  essayCount: number;
  durationMinutes: number;
}

export const ASSESSMENT_PRESETS: readonly AssessmentPreset[] = [
  {
    id: 'standar',
    label: 'Paket Standar (15 PG + 5 Uraian = 20 Soal)',
    pgCount: 15,
    essayCount: 5,
    durationMinutes: 80,
  },
  {
    id: 'ringkas',
    label: 'Paket Ringkas (7 PG + 3 Uraian = 10 Soal)',
    pgCount: 7,
    essayCount: 3,
    durationMinutes: 45,
  },
  {
    id: 'khusus_pg',
    label: 'Khusus PG (10 PG = 10 Soal)',
    pgCount: 10,
    essayCount: 0,
    durationMinutes: 40,
  },
  {
    id: 'lengkap',
    label: 'Paket Lengkap (20 PG + 5 Uraian = 25 Soal)',
    pgCount: 20,
    essayCount: 5,
    durationMinutes: 90,
  },
];

export interface AssessmentProportionEstimate {
  total: number;
  pgCount: number;
  essayCount: number;
  lotsCount: number;
  lotsPct: number;
  motsCount: number;
  motsPct: number;
  hotsCount: number;
  hotsPct: number;
}

export function calculateAssessmentProportion(
  pgCount: number,
  essayCount: number,
): AssessmentProportionEstimate {
  const safePg = Math.max(0, Math.min(25, Math.round(Number(pgCount) || 0)));
  const safeEssay = Math.max(0, Math.min(10, Math.round(Number(essayCount) || 0)));
  const total = safePg + safeEssay;

  if (total <= 0) {
    return {
      total: 0,
      pgCount: 0,
      essayCount: 0,
      lotsCount: 0,
      lotsPct: 0,
      motsCount: 0,
      motsPct: 0,
      hotsCount: 0,
      hotsPct: 0,
    };
  }

  let lotsCount = Math.round(total * 0.3);
  let motsCount = Math.round(total * 0.4);
  let hotsCount = total - lotsCount - motsCount;

  if (hotsCount < 0) {
    motsCount = Math.max(0, motsCount + hotsCount);
    hotsCount = Math.max(0, total - lotsCount - motsCount);
  }
  if (total === 1) {
    lotsCount = 0;
    motsCount = 1;
    hotsCount = 0;
  }

  return {
    total,
    pgCount: safePg,
    essayCount: safeEssay,
    lotsCount,
    lotsPct: Math.round((lotsCount / total) * 100),
    motsCount,
    motsPct: Math.round((motsCount / total) * 100),
    hotsCount,
    hotsPct: Math.round((hotsCount / total) * 100),
  };
}

export function chunkArray<T>(items: readonly T[], maxBatchSize = 10): T[][] {
  const size = Math.max(1, Math.floor(maxBatchSize));
  const result: T[][] = [];
  for (let i = 0; i < items.length; i += size) {
    result.push(items.slice(i, i + size));
  }
  return result;
}

export function isEssayFormat(bentukSoal: unknown): boolean {
  const text = String(bentukSoal ?? '').toLowerCase();
  return text.includes('uraian') || text.includes('esai') || text.includes('essay');
}

export function normalizeCognitiveLevel(level: unknown): 'LOTS' | 'MOTS' | 'HOTS' {
  const upper = String(level ?? '').trim().toUpperCase();
  if (upper.includes('HOTS') || /\bC[456]\b/.test(upper)) return 'HOTS';
  if (upper.includes('MOTS') || /\bC3\b/.test(upper)) return 'MOTS';
  return 'LOTS';
}

export function mergeAssessmentQuestions(
  blueprint: KisiKisiItem[],
  rawItems: AssessmentQuestionItem[],
): AssessmentQuestionItem[] {
  const bpMap = new Map<number, KisiKisiItem>();
  for (const row of blueprint) {
    bpMap.set(Number(row.nomor_soal), row);
  }

  const normalized = (Array.isArray(rawItems) ? rawItems : []).map((raw, idx) => {
    const obj = raw as unknown as Record<string, unknown>;
    const nomor = Number(obj.nomor_soal ?? idx + 1) || idx + 1;
    const bp = bpMap.get(nomor);

    const rawOpsi =
      obj.opsi && typeof obj.opsi === 'object'
        ? (obj.opsi as Record<string, unknown>)
        : undefined;
    const opsi = rawOpsi
      ? {
          A: toDisplayText(rawOpsi.A ?? rawOpsi.a, ''),
          B: toDisplayText(rawOpsi.B ?? rawOpsi.b, ''),
          C: toDisplayText(rawOpsi.C ?? rawOpsi.c, ''),
          D: toDisplayText(rawOpsi.D ?? rawOpsi.d, ''),
        }
      : undefined;

    const bentuk = toDisplayText(
      obj.bentuk_soal ?? bp?.bentuk_soal,
      opsi && (opsi.A || opsi.B) ? 'Pilihan Ganda' : 'Uraian',
    );
    const bobot =
      Number(obj.bobot_skor ?? obj.skor ?? bp?.bobot_skor) ||
      (isEssayFormat(bentuk) ? 5 : 2);

    return {
      nomor_soal: nomor,
      bentuk_soal: bentuk,
      level_kognitif: normalizeCognitiveLevel(
        obj.level_kognitif ?? bp?.level_kognitif ?? bp?.taksonomi_bloom,
      ),
      taksonomi_bloom: toDisplayText(obj.taksonomi_bloom ?? bp?.taksonomi_bloom, ''),
      jenis_stimulus: toDisplayText(obj.jenis_stimulus ?? bp?.jenis_stimulus, ''),
      stimulus: toDisplayText(obj.stimulus ?? obj.wacana ?? obj.teks_stimulus, ''),
      pertanyaan: toDisplayText(obj.pertanyaan ?? obj.pokok_soal ?? obj.soal, '-'),
      opsi,
      kunci_jawaban: toDisplayText(
        obj.kunci_jawaban ?? obj.kunci ?? obj.jawaban_model,
        '-',
      ),
      pembahasan: toDisplayText(obj.pembahasan ?? obj.penjelasan, ''),
      pedoman_penskoran: toDisplayText(
        obj.pedoman_penskoran ?? obj.rubrik_penskoran ?? obj.rubrik,
        '',
      ),
      bobot_skor: bobot,
    } satisfies AssessmentQuestionItem;
  });

  return normalized.sort((a, b) => a.nomor_soal - b.nomor_soal);
}

export function computeAssessmentRekap(
  kisiKisi: KisiKisiItem[],
  items: AssessmentQuestionItem[],
  fallback?: Partial<RekapProporsiAsesmen> | null,
): RekapProporsiAsesmen {
  const source = kisiKisi.length > 0 ? kisiKisi : items;
  const total = source.length || Number(fallback?.total_soal) || 0;

  let jumlahPg = 0;
  let jumlahUraian = 0;
  let lotsCount = 0;
  let motsCount = 0;
  let hotsCount = 0;
  let skorMaksimal = 0;

  for (const row of source) {
    if (isEssayFormat(row.bentuk_soal)) {
      jumlahUraian += 1;
    } else {
      jumlahPg += 1;
    }
    const lvl = normalizeCognitiveLevel(row.level_kognitif ?? row.taksonomi_bloom);
    if (lvl === 'LOTS') lotsCount += 1;
    else if (lvl === 'MOTS') motsCount += 1;
    else hotsCount += 1;

    skorMaksimal += Number(row.bobot_skor) || (isEssayFormat(row.bentuk_soal) ? 5 : 2);
  }

  return {
    total_soal: total,
    jumlah_pg: source.length > 0 ? jumlahPg : Number(fallback?.jumlah_pg) || 0,
    jumlah_uraian:
      source.length > 0 ? jumlahUraian : Number(fallback?.jumlah_uraian) || 0,
    lots_count: source.length > 0 ? lotsCount : Number(fallback?.lots_count) || 0,
    lots_pct:
      total > 0
        ? Math.round(
            ((source.length > 0 ? lotsCount : Number(fallback?.lots_count) || 0) /
              total) *
              100,
          )
        : 0,
    mots_count: source.length > 0 ? motsCount : Number(fallback?.mots_count) || 0,
    mots_pct:
      total > 0
        ? Math.round(
            ((source.length > 0 ? motsCount : Number(fallback?.mots_count) || 0) /
              total) *
              100,
          )
        : 0,
    hots_count: source.length > 0 ? hotsCount : Number(fallback?.hots_count) || 0,
    hots_pct:
      total > 0
        ? Math.round(
            ((source.length > 0 ? hotsCount : Number(fallback?.hots_count) || 0) /
              total) *
              100,
          )
        : 0,
    skor_maksimal:
      source.length > 0 ? skorMaksimal : Number(fallback?.skor_maksimal) || 100,
  };
}

function resolveAssessmentFilenameParts(pkg: FullAssessmentPackage): {
  mapel: string;
  bab: string;
  kelasNum: string;
} {
  const mapel = sanitizeFilenameSegment(
    pkg.identitas_terkunci?.subject_area ||
      pkg.metadata_asesmen?.subject_area ||
      'Mapel',
    'Mapel',
  );
  const bab = sanitizeFilenameSegment(
    pkg.metadata_asesmen?.chapter_title || pkg.metadata_asesmen?.bab || 'Bab',
    'Bab',
  );
  const grade = pkg.metadata_asesmen?.grade_level;
  const kelasRaw = pkg.metadata_asesmen?.kelas || '';
  const match = kelasRaw.match(/\d+/);
  const kelasNum = grade ? String(grade) : match ? match[0] : '7';
  return { mapel, bab, kelasNum };
}

export function buildFullAssessmentDocxFilename(
  pkg: FullAssessmentPackage,
): string {
  const { mapel, bab, kelasNum } = resolveAssessmentFilenameParts(pkg);
  return `Paket_Asesmen_${mapel}_${bab}_Kelas_${kelasNum}.docx`;
}

export function buildExamPaperOnlyDocxFilename(
  pkg: FullAssessmentPackage,
): string {
  const { mapel, bab, kelasNum } = resolveAssessmentFilenameParts(pkg);
  return `Naskah_Soal_${mapel}_${bab}_Kelas_${kelasNum}.docx`;
}

export function buildAssessmentExcelFilename(
  pkg: FullAssessmentPackage,
): string {
  const { mapel, bab, kelasNum } = resolveAssessmentFilenameParts(pkg);
  return `Kisi_Kisi_Asesmen_${mapel}_${bab}_Kelas_${kelasNum}.xlsx`;
}

/**
 * Splits a comma-separated curriculum element string (e.g. "Bilangan, Aljabar, Geometri")
 * into clean, deduplicated badge labels for UI display.
 */
export function parseElementBadges(elemen?: string | null): string[] {
  if (typeof elemen !== 'string') return [];
  const seen = new Set<string>();
  const result: string[] = [];
  for (const part of elemen.split(',')) {
    const cleaned = part.trim();
    if (!cleaned) continue;
    const key = cleaned.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      result.push(cleaned);
    }
  }
  return result;
}

/**
 * Formats multi-element Fase D CP text for readable on-screen display by inserting
 * line breaks before numbered elements (e.g. "1. ", "2. ", "3. ") and discipline
 * markers (e.g. "[Seni Rupa]", "[Seni Musik]") when not already on a new line.
 * Pure display helper — never use to mutate the raw cp_text sent to backend APIs.
 */
export function formatCpDisplayText(rawCpText?: string | null): string {
  if (typeof rawCpText !== 'string') return '';
  const normalized = rawCpText
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .split('\n')
    .map((line) => line.trim())
    .join('\n')
    .trim();

  if (!normalized) return '';

  return normalized
    .replace(/[ \t]+(?=(?:[1-9]|1[0-9])\.\s+[A-ZÀ-ÿ])/g, '\n')
    .replace(/[ \t]+(?=\[[A-ZÀ-ÿ][^\]]{1,40}\])/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
