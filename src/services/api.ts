import type {
  AdminDashboardResponse,
  AppSettings,
  ClassroomPayload,
  CurriculumEdition,
  CurriculumMasterPayload,
  DeleteClassroomResponse,
  GenerateAnnualPlanRequest,
  GenerateAnnualPlanResponse,
  GenerateAssessmentBlueprintRequest,
  GenerateAssessmentBlueprintResponse,
  GenerateAssessmentQuestionsRequest,
  GenerateAssessmentQuestionsResponse,
  GenerateMeetingRequest,
  GenerateRppmHeaderRequest,
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  GetCurriculumResponse,
  LoginResponse,
  SaveClassroomResponse,
  SaveSchoolProfileResponse,
  SchoolProfile,
  SemesterType,
  TeacherAccountPayload,
} from '../types';

export const API_ENDPOINT =
  'https://mcoqkzuuqoydygfsdicx.supabase.co/functions/v1/smooth-function';

export class SessionExpiredError extends Error {
  public readonly status = 401;

  constructor(message: string) {
    super(message);
    this.name = 'SessionExpiredError';
  }
}

export class ApiRequestError extends Error {
  public readonly status: number;

  constructor(message: string, status: number) {
    super(message);
    this.name = 'ApiRequestError';
    this.status = status;
  }
}

function extractErrorMessage(payload: unknown, fallback: string): string {
  if (payload && typeof payload === 'object') {
    const obj = payload as Record<string, unknown>;
    const candidate = obj.error ?? obj.message ?? obj.detail;
    if (typeof candidate === 'string' && candidate.trim().length > 0) {
      return candidate.trim();
    }
  }
  return fallback;
}

async function postToBackend<T>(
  body: Record<string, unknown>,
  sessionToken?: string,
): Promise<T> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };

  if (sessionToken) {
    headers['x-session-token'] = sessionToken;
  }

  let response: Response;
  try {
    response = await fetch(API_ENDPOINT, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
    });
  } catch {
    throw new ApiRequestError(
      'Tidak dapat terhubung ke server. Periksa koneksi internet Anda lalu coba kembali.',
      0,
    );
  }

  let data: unknown = null;
  const contentType = response.headers.get('content-type') ?? '';
  if (contentType.includes('application/json')) {
    try {
      data = await response.json();
    } catch {
      data = null;
    }
  } else {
    try {
      const text = await response.text();
      if (text.trim().startsWith('{') || text.trim().startsWith('[')) {
        data = JSON.parse(text);
      } else if (
        text.trim().length > 0 &&
        text.trim().length < 240 &&
        !text.includes('<!doctype')
      ) {
        data = { message: text.trim() };
      }
    } catch {
      data = null;
    }
  }

  if (response.status === 401) {
    const msg = extractErrorMessage(
      data,
      'Sesi Anda telah berakhir atau akun sedang digunakan pada perangkat lain. Silakan masuk kembali.',
    );
    throw new SessionExpiredError(msg);
  }

  if (!response.ok) {
    const fallback = `Permintaan gagal diproses oleh server (Kode ${response.status}).`;
    throw new ApiRequestError(extractErrorMessage(data, fallback), response.status);
  }

  if (!data || typeof data !== 'object') {
    throw new ApiRequestError(
      'Respons server tidak valid. Pastikan layanan backend aktif.',
      response.status,
    );
  }

  return data as T;
}

/* ======================================================
 * ALUR 1: LOGIN TERPADU (ADMIN & GURU)
 * ====================================================== */

export async function loginAccount(
  username: string,
  password: string,
): Promise<LoginResponse> {
  return postToBackend<LoginResponse>({
    action: 'login',
    username: username.trim(),
    password,
  });
}

/* ======================================================
 * ALUR 2: API PANEL ADMIN
 * ====================================================== */

export async function adminGetDashboard(
  sessionToken: string,
): Promise<AdminDashboardResponse> {
  return postToBackend<AdminDashboardResponse>(
    {
      action: 'admin_get_dashboard',
      session_token: sessionToken,
    },
    sessionToken,
  );
}

export async function adminSaveSettings(
  sessionToken: string,
  activeSemester: SemesterType,
  academicYear: string,
): Promise<{ success?: boolean; app_settings?: AppSettings; message?: string }> {
  return postToBackend(
    {
      action: 'admin_save_settings',
      active_semester: activeSemester,
      academic_year: academicYear.trim(),
    },
    sessionToken,
  );
}

export async function adminSaveTeacher(
  sessionToken: string,
  teacher: TeacherAccountPayload,
): Promise<{ success?: boolean; message?: string }> {
  return postToBackend(
    {
      action: 'admin_save_teacher',
      teacher,
    },
    sessionToken,
  );
}

export async function adminToggleTeacherActive(
  sessionToken: string,
  teacherId: string,
  isActive: boolean,
): Promise<{ success?: boolean; message?: string }> {
  return postToBackend(
    {
      action: 'admin_toggle_active',
      id: teacherId,
      teacher_id: teacherId,
      is_active: isActive,
    },
    sessionToken,
  );
}

export async function adminResetQuota(
  sessionToken: string,
  options: { reset_all: true } | { reset_all?: false; teacher_id: string },
): Promise<{ success?: boolean; message?: string }> {
  if ('reset_all' in options && options.reset_all) {
    return postToBackend(
      {
        action: 'admin_reset_quota',
        reset_all: true,
      },
      sessionToken,
    );
  }
  const teacherId = (options as { teacher_id: string }).teacher_id;
  return postToBackend(
    {
      action: 'admin_reset_quota',
      id: teacherId,
      teacher_id: teacherId,
      reset_all: false,
    },
    sessionToken,
  );
}

export async function adminDeleteTeacher(
  sessionToken: string,
  teacherId: string,
): Promise<{ success?: boolean; message?: string }> {
  return postToBackend(
    {
      action: 'admin_delete_teacher',
      id: teacherId,
      teacher_id: teacherId,
    },
    sessionToken,
  );
}

export async function adminSaveCurriculum(
  sessionToken: string,
  curriculum: CurriculumMasterPayload,
): Promise<{ success?: boolean; message?: string }> {
  return postToBackend(
    {
      action: 'admin_save_curriculum',
      curriculum,
    },
    sessionToken,
  );
}

export async function adminDeleteCurriculum(
  sessionToken: string,
  curriculumId: string,
): Promise<{ success?: boolean; message?: string }> {
  return postToBackend(
    {
      action: 'admin_delete_curriculum',
      id: curriculumId,
      curriculum_id: curriculumId,
    },
    sessionToken,
  );
}

/* ======================================================
 * ALUR 3: API STUDIO GURU
 * ====================================================== */

export async function getTeacherCurriculum(
  sessionToken: string,
  curriculumEdition?: CurriculumEdition,
): Promise<GetCurriculumResponse> {
  return postToBackend<GetCurriculumResponse>(
    {
      action: 'get_curriculum',
      session_token: sessionToken,
      ...(curriculumEdition ? { curriculum_edition: curriculumEdition } : {}),
    },
    sessionToken,
  );
}

export async function saveSchoolProfile(
  sessionToken: string,
  schoolProfile: SchoolProfile,
): Promise<SaveSchoolProfileResponse> {
  return postToBackend<SaveSchoolProfileResponse>(
    {
      action: 'save_school_profile',
      session_token: sessionToken,
      school_profile: schoolProfile,
    },
    sessionToken,
  );
}

export async function saveClassroom(
  sessionToken: string,
  classroom: ClassroomPayload,
): Promise<SaveClassroomResponse> {
  return postToBackend<SaveClassroomResponse>(
    {
      action: 'save_classroom',
      classroom,
    },
    sessionToken,
  );
}

export async function deleteClassroom(
  sessionToken: string,
  classroomId: string,
): Promise<DeleteClassroomResponse> {
  return postToBackend<DeleteClassroomResponse>(
    {
      action: 'delete_classroom',
      id: classroomId,
      classroom_id: classroomId,
    },
    sessionToken,
  );
}

export async function generateRppmHeader(
  sessionToken: string,
  input: GenerateRppmHeaderRequest,
): Promise<GenerateRppmHeaderResponse> {
  const payload: Record<string, unknown> = {
    action: 'generate_rppm_header',
    session_token: sessionToken,
    cp_text: input.cp_text.trim(),
    chapter_title: input.chapter_title.trim(),
    topic_title: input.topic_title.trim(),
    jp_per_meeting: input.jp_per_meeting,
    extra_note: input.extra_note.trim(),
  };

  if (input.classroom_id) {
    payload.classroom_id = input.classroom_id;
  }
  if (input.anonymous_mode) {
    payload.anonymous_mode = true;
  }
  if (input.subject_area) {
    payload.subject_area = input.subject_area.trim();
  }
  if (input.semester) {
    payload.semester = input.semester;
  }
  if (input.virtual_classroom) {
    payload.virtual_classroom = input.virtual_classroom;
  }
  if (input.school_profile_override) {
    payload.school_profile_override = input.school_profile_override;
  }
  if (input.curriculum_edition) {
    payload.curriculum_edition = input.curriculum_edition;
  }

  return postToBackend<GenerateRppmHeaderResponse>(payload, sessionToken);
}

export async function generateMeetingRppm(
  sessionToken: string,
  input: GenerateMeetingRequest,
): Promise<GeneratedMeetingResponse> {
  const payload: Record<string, unknown> = {
    action: 'generate',
    session_token: sessionToken,
    cp_text: input.cp_text.trim(),
    chapter_title: input.chapter_title.trim(),
    topic_title: input.topic_title.trim(),
    meeting_plan_topic: (input.meeting_plan_topic ?? '').trim(),
    meeting_plan_tp: (input.meeting_plan_tp ?? '').trim(),
    allocated_jp: input.allocated_jp,
    meeting_number: input.meeting_number,
    total_meetings: input.total_meetings,
    previous_meetings_summary: input.previous_meetings_summary,
    extra_note: input.extra_note.trim(),
  };

  if (input.classroom_id) {
    payload.classroom_id = input.classroom_id;
  }
  if (input.anonymous_mode) {
    payload.anonymous_mode = true;
  }
  if (input.subject_area) {
    payload.subject_area = input.subject_area.trim();
  }
  if (input.semester) {
    payload.semester = input.semester;
  }
  if (input.virtual_classroom) {
    payload.virtual_classroom = input.virtual_classroom;
  }
  if (input.school_profile_override) {
    payload.school_profile_override = input.school_profile_override;
  }
  if (input.curriculum_edition) {
    payload.curriculum_edition = input.curriculum_edition;
  }

  return postToBackend<GeneratedMeetingResponse>(payload, sessionToken);
}

export async function generateAnnualPlan(
  sessionToken: string,
  input: GenerateAnnualPlanRequest,
): Promise<GenerateAnnualPlanResponse> {
  const payload: Record<string, unknown> = {
    action: 'generate_annual_plan',
    session_token: sessionToken,
    grade_level: input.grade_level,
    jp_per_week: input.jp_per_week,
    effective_weeks_ganjil: input.effective_weeks_ganjil,
    effective_weeks_genap: input.effective_weeks_genap,
    extra_note: input.extra_note.trim(),
  };

  if (input.anonymous_mode) {
    payload.anonymous_mode = true;
  }
  if (input.subject_area) {
    payload.subject_area = input.subject_area.trim();
  }
  if (input.curriculum_edition) {
    payload.curriculum_edition = input.curriculum_edition;
  }

  return postToBackend<GenerateAnnualPlanResponse>(payload, sessionToken);
}

export async function generateAssessmentBlueprint(
  sessionToken: string,
  input: GenerateAssessmentBlueprintRequest,
): Promise<GenerateAssessmentBlueprintResponse> {
  const payload: Record<string, unknown> = {
    action: 'generate_assessment_blueprint',
    session_token: sessionToken,
    anonymous_mode: Boolean(input.anonymous_mode),
    grade_level: input.grade_level,
    chapter_title: input.chapter_title.trim(),
    cp_text: input.cp_text.trim(),
    assessment_type: input.assessment_type.trim(),
    pg_count: input.pg_count,
    essay_count: input.essay_count,
    duration_minutes: input.duration_minutes,
    extra_note: input.extra_note.trim(),
  };

  if (input.subject_area) {
    payload.subject_area = input.subject_area.trim();
  }
  if (input.semester) {
    payload.semester = input.semester;
  }
  if (input.curriculum_edition) {
    payload.curriculum_edition = input.curriculum_edition;
  }

  return postToBackend<GenerateAssessmentBlueprintResponse>(payload, sessionToken);
}

export async function generateAssessmentQuestions(
  sessionToken: string,
  input: GenerateAssessmentQuestionsRequest,
): Promise<GenerateAssessmentQuestionsResponse> {
  const payload: Record<string, unknown> = {
    action: 'generate_assessment_questions',
    session_token: sessionToken,
    anonymous_mode: Boolean(input.anonymous_mode),
    grade_level: input.grade_level,
    chapter_title: input.chapter_title.trim(),
    assessment_type: input.assessment_type.trim(),
    kisi_kisi_batch: input.kisi_kisi_batch,
    is_final_batch: Boolean(input.is_final_batch),
    total_soal_paket: input.total_soal_paket,
    extra_note: input.extra_note.trim(),
  };

  if (input.subject_area) {
    payload.subject_area = input.subject_area.trim();
  }
  if (input.semester) {
    payload.semester = input.semester;
  }

  return postToBackend<GenerateAssessmentQuestionsResponse>(payload, sessionToken);
}
