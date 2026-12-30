export type UserRole = 'admin' | 'teacher';

export type NipType = 'NIP' | 'NIPPPK';

export type SemesterType = 'Ganjil' | 'Genap';

export type CurriculumEdition = 'cp_baru' | 'cp_lama';

export interface AppSettings {
  active_semester: SemesterType;
  academic_year: string;
}

export interface IdentitasTerkunci {
  full_name: string;
  nip_type: NipType;
  nip: string;
  subject_area: string;
  school_name: string;
  principal_name: string;
  principal_nip_type: NipType;
  principal_nip: string;
  is_anonymous?: boolean;
}

export interface QuotaInfo {
  limit: number;
  used: number;
  remaining: number;
}

export type RegionType =
  | 'perkotaan'
  | 'pesisir'
  | 'agraris'
  | 'industri'
  | 'pinggiran';

export type ProjectorAvailability = 'available' | 'shared_limited' | 'none';
export type InternetInClassroom = 'stable' | 'unstable' | 'none';
export type StudentDevicePolicy = 'allowed' | 'limited' | 'banned';

export interface AnnualChapterRef {
  bab: string;
  semester: SemesterType;
  total_jp: number;
  tp_list: string[];
}

export interface AnnualGradeRef {
  grade_level: number;
  tahun_ajaran: string;
  jp_per_week: number;
  updated_at: string;
  chapters: AnnualChapterRef[];
}

export interface SchoolProfile {
  environment: {
    region_type: RegionType;
    local_context_tags: string[];
    local_wisdom_notes: string;
  };
  infrastructure: {
    projector_availability: ProjectorAvailability;
    internet_in_classroom: InternetInClassroom;
    student_device_policy: StudentDevicePolicy;
  };
  school_culture: {
    jp_duration_minutes: number;
  };
  annual_plan_refs?: Record<string, AnnualGradeRef>;
  default_jp_per_week?: number;
  onboarding_confirmed?: boolean;
  curriculum_edition?: CurriculumEdition;
  print_city?: string;
  print_date?: string;
}

export type DominantVibe =
  | 'aktif_mudah_terdistraksi'
  | 'pasif_butuh_pancingan'
  | 'kolaboratif_mandiri'
  | 'kompetitif_antusias';

export interface ReadinessDistributionPct {
  needs_scaffolding: number;
  on_track: number;
  ready_for_challenge: number;
}

export interface StudentProfile {
  interaction_dynamics: {
    dominant_vibe: DominantVibe;
  };
  readiness_distribution_pct: ReadinessDistributionPct;
  special_needs: {
    has_special_needs: boolean;
    accommodations: string[];
  };
}

export interface Classroom {
  id: string;
  grade_level: 7 | 8 | 9;
  name: string;
  student_count: number;
  student_profile: StudentProfile;
}

export interface ClassroomPayload {
  id?: string;
  grade_level: 7 | 8 | 9;
  name: string;
  student_count: number;
  student_profile: StudentProfile;
}

export interface CurriculumMasterItem {
  id: string;
  subject_area: string;
  grade_level: 7 | 8 | 9;
  semester: SemesterType;
  elemen: string;
  cp_text: string;
  chapters: string[];
  curriculum_edition?: CurriculumEdition;
  updated_at?: string;
}

export interface CurriculumMasterPayload {
  id?: string;
  subject_area: string;
  grade_level: 7 | 8 | 9;
  semester: SemesterType;
  elemen: string;
  cp_text: string;
  chapters: string[];
  curriculum_edition?: CurriculumEdition;
}

export interface TeacherAccount {
  id: string;
  username: string;
  full_name: string;
  nip_type: NipType;
  nip: string;
  subject_area: string;
  school_name: string;
  principal_name: string;
  principal_nip_type: NipType;
  principal_nip: string;
  quota_limit: number;
  quota_used: number;
  expired_at: string | null;
  is_active: boolean;
  created_at?: string;
}

export interface TeacherAccountPayload {
  id?: string;
  username: string;
  password?: string;
  full_name: string;
  nip_type: NipType;
  nip: string;
  subject_area: string;
  school_name: string;
  principal_name: string;
  principal_nip_type: NipType;
  principal_nip: string;
  quota_limit: number;
  expired_at: string | null;
  is_active: boolean;
}

export interface UsageLogItem {
  id: string;
  created_at: string;
  teacher_name: string;
  school_name: string;
  subject_area: string;
  chapter_title: string;
  topic_title?: string;
  meeting_info?: string;
  meeting_number?: number;
  total_meetings?: number;
  allocated_jp: number;
}

export interface AdminDashboardResponse {
  app_settings: AppSettings;
  teachers: TeacherAccount[];
  curriculum?: CurriculumMasterItem[];
  curriculum_master?: CurriculumMasterItem[];
  usage_logs: UsageLogItem[];
  stats?: {
    total_teachers?: number;
    active_teachers?: number;
    total_generated?: number;
  };
}

export interface LoginResponse {
  session_token: string;
  role: UserRole;
  username?: string;
  identitas_terkunci?: Partial<IdentitasTerkunci> | null;
  app_settings?: Partial<AppSettings> | null;
  quota?: Partial<QuotaInfo> | null;
  school_profile?: Partial<SchoolProfile> | null;
  classrooms?: Classroom[] | null;
  curriculum?: CurriculumMasterItem[] | null;
  curriculum_edition?: CurriculumEdition | null;
}

export interface AdminStoredSession {
  role: 'admin';
  session_token: string;
  username: string;
}

export interface TeacherStoredSession {
  role: 'teacher';
  session_token: string;
  username: string;
  identitas_terkunci: IdentitasTerkunci;
  app_settings: AppSettings;
  quota: QuotaInfo;
  school_profile: SchoolProfile;
  classrooms: Classroom[];
  curriculum: CurriculumMasterItem[];
  curriculum_edition?: CurriculumEdition;
}

export type StoredSession = AdminStoredSession | TeacherStoredSession;

export interface MetadataSesi {
  kelas: string;
  jumlah_murid: number;
  alokasi_waktu: string;
  allocated_jp?: number;
  total_minutes?: number;
  tanggal_dibuat: string;
  tahun_ajaran?: string;
  semester?: string;
  bab?: string;
  pertemuan_ke?: number;
  total_pertemuan?: number;
}

export interface LangkahPembukaan {
  durasi_menit: number;
  prinsip_belajar?: string;
  aktivitas_resmi: string[];
  skrip_aksi_guru: string[];
}

export interface LangkahInti {
  durasi_menit: number;
  prinsip_belajar: string;
  aktivitas_resmi: string[];
  skrip_aksi_guru: string[];
}

export interface LangkahPenutup {
  durasi_menit: number;
  aktivitas_resmi: string[];
  pertanyaan_refleksi_murid: string[];
}

export interface CeklisObservasiItem {
  indikator: string;
  mulai_berkembang: string;
  cakap: string;
  mahir: string;
}

export interface SoalEvaluasiItem {
  pertanyaan: string;
  kunci_atau_pedoman: string;
}

export type AntisipasiMiskonsepsiItem =
  | string
  | {
      miskonsepsi?: string;
      cara_meluruskan?: string;
      [key: string]: unknown;
    };

export interface PerangkatData {
  judul_perangkat?: string;
  subtopik_pertemuan?: string;
  ringkasan_materi_pertemuan?: string;
  tujuan_pembelajaran: string[];
  dimensi_profil_lulusan: string[];
  praktik_pedagogis: {
    model_atau_metode: string;
    lingkungan_belajar: string;
    media_dan_bahan: string[];
  };
  pertanyaan_pemantik: string[];
  langkah_pembelajaran: {
    pembukaan: LangkahPembukaan;
    inti_memahami: LangkahInti;
    inti_mengaplikasi: LangkahInti;
    penutup_merefleksi: LangkahPenutup;
  };
  diferensiasi_pembelajaran: {
    pendampingan: string;
    reguler: string;
    pengayaan: string;
  };
  lembar_kerja_murid: {
    judul_lkm: string;
    petunjuk_singkat: string[];
    studi_kasus_kontekstual: string;
    tugas_dan_pertanyaan: string[];
  };
  asesmen: {
    teknik: string;
    ceklis_observasi_cepat: CeklisObservasiItem[];
    soal_evaluasi_singkat: SoalEvaluasiItem[];
  };
  antisipasi_miskonsepsi: AntisipasiMiskonsepsiItem[];
  plan_b_darurat: string;
}

export interface MetadataBab {
  kelas: string;
  grade_level?: number;
  rombel?: string;
  fase?: string;
  jumlah_murid?: number;
  bab: string;
  cp_text: string;
  total_pertemuan: number;
  total_jp: number;
  jp_per_meeting: number[];
  alokasi_waktu_ringkas: string;
  rincian_jp: string;
  tahun_ajaran: string;
  semester: string;
  tanggal_dibuat: string;
}

export interface RencanaPertemuanItem {
  pertemuan_ke: number;
  alokasi_jp: number;
  topik_pertemuan: string;
  tujuan_pembelajaran: string;
}

export interface SoalPilihanGanda {
  pertanyaan: string;
  opsi: {
    A?: string;
    B?: string;
    C?: string;
    D?: string;
    [key: string]: string | undefined;
  };
  kunci: string;
  pembahasan?: string;
}

export interface SoalUraian {
  pertanyaan: string;
  pedoman_penskoran: string;
}

export interface AsesmenBab {
  diagnostik?: string[];
  formatif?: string[];
  sumatif_non_tes?: {
    produk_atau_proyek?: string;
    praktik_atau_kinerja?: string;
  };
  soal_pilihan_ganda?: SoalPilihanGanda[];
  soal_uraian?: SoalUraian[];
}

export interface KerangkaBab {
  cp_fokus_bab?: string;
  identifikasi_kesiapan_murid?: {
    pengetahuan_awal?: string;
    minat?: string;
    latar_belakang?: string;
    kebutuhan_belajar?: {
      visual?: string;
      auditori?: string;
      kinestetik?: string;
    };
  };
  karakteristik_materi?: {
    jenis_pengetahuan?: {
      konseptual?: string;
      prosedural?: string;
    };
    relevansi_kehidupan_nyata?: string;
    tingkat_kesulitan?: string;
    struktur_materi?: string;
    integrasi_nilai_karakter?: Array<{
      nilai?: string;
      deskripsi?: string;
    }>;
  };
  dimensi_profil_lulusan?: Array<
    | string
    | {
        dimensi?: string;
        deskripsi?: string;
      }
  >;
  lintas_disiplin_ilmu?: Array<
    | string
    | {
        mata_pelajaran?: string;
        keterkaitan?: string;
      }
  >;
  rencana_pertemuan?: RencanaPertemuanItem[];
  topik_pembelajaran_kontekstual?: string;
  kerangka_pembelajaran?: {
    praktik_pedagogis?: {
      model_pembelajaran?: string;
      pendekatan_deep_learning?: {
        mindful?: string;
        meaningful?: string;
        joyful?: string;
      };
      metode_pembelajaran?: string;
      strategi_diferensiasi?: {
        konten?: string;
        proses?: string;
        produk?: string;
      };
    };
    kemitraan_pembelajaran?: {
      lingkungan_sekolah?: string;
      lingkungan_masyarakat?: string;
      mitra_pendukung?: string;
    };
    lingkungan_belajar?: {
      ruang_fisik?: string;
      ruang_virtual_atau_luring?: string;
      budaya_belajar?: string;
    };
    pemanfaatan_digital?: string[];
  };
  asesmen_bab?: AsesmenBab;
}

export interface VirtualClassroomInput {
  grade_level: 7 | 8 | 9;
  name?: string;
  student_count: number;
  student_profile: StudentProfile;
}

export interface SchoolProfileOverrideInput {
  environment: SchoolProfile['environment'];
  infrastructure: SchoolProfile['infrastructure'];
  school_culture: SchoolProfile['school_culture'];
}

export interface GenerateRppmHeaderRequest {
  classroom_id?: string;
  cp_text: string;
  chapter_title: string;
  topic_title: string;
  jp_per_meeting: number[];
  extra_note: string;
  anonymous_mode?: boolean;
  subject_area?: string;
  semester?: SemesterType;
  virtual_classroom?: VirtualClassroomInput;
  school_profile_override?: SchoolProfileOverrideInput;
  curriculum_edition?: CurriculumEdition;
}

export interface GenerateRppmHeaderResponse {
  success?: boolean;
  identitas_terkunci: IdentitasTerkunci;
  app_settings?: AppSettings;
  metadata_bab: MetadataBab;
  kerangka_bab: KerangkaBab;
  audit_warnings?: string[];
}

export interface GenerateMeetingRequest {
  classroom_id?: string;
  cp_text: string;
  chapter_title: string;
  topic_title: string;
  meeting_plan_topic?: string;
  meeting_plan_tp?: string;
  allocated_jp: number;
  meeting_number: number;
  total_meetings: number;
  previous_meetings_summary: string[];
  extra_note: string;
  anonymous_mode?: boolean;
  subject_area?: string;
  semester?: SemesterType;
  virtual_classroom?: VirtualClassroomInput;
  school_profile_override?: SchoolProfileOverrideInput;
  curriculum_edition?: CurriculumEdition;
}

export interface GeneratedMeetingResponse {
  success?: boolean;
  identitas_terkunci: IdentitasTerkunci;
  app_settings?: AppSettings;
  metadata_sesi: MetadataSesi;
  perangkat: PerangkatData;
  audit_warnings?: string[];
  quota?: QuotaInfo;
}

export interface SaveSchoolProfileResponse {
  success?: boolean;
  school_profile?: SchoolProfile;
  message?: string;
}

export interface SaveClassroomResponse {
  success?: boolean;
  classroom?: Classroom;
  classrooms?: Classroom[];
  id?: string;
  message?: string;
}

export interface DeleteClassroomResponse {
  success?: boolean;
  classrooms?: Classroom[];
  message?: string;
}

export interface GetCurriculumResponse {
  success?: boolean;
  curriculum?: CurriculumMasterItem[];
  curriculum_edition?: CurriculumEdition;
  app_settings?: Partial<AppSettings>;
  message?: string;
}

export interface GenerateAnnualPlanRequest {
  grade_level: 7 | 8 | 9;
  jp_per_week: number;
  effective_weeks_ganjil: number;
  effective_weeks_genap: number;
  extra_note: string;
  anonymous_mode?: boolean;
  subject_area?: string;
  curriculum_edition?: CurriculumEdition;
}

export interface MetadataTahunan {
  kelas: string;
  grade_level: number;
  tahun_ajaran: string;
  semester_aktif?: string;
  jp_per_minggu: number;
  pekan_efektif_ganjil: number;
  pekan_efektif_genap: number;
  total_jp_ganjil: number;
  total_jp_genap: number;
  total_jp_tahun: number;
  tanggal_dibuat: string;
}

export interface AtpRowItem {
  kode_tp: string;
  semester: string;
  bab: string;
  elemen: string;
  tujuan_pembelajaran: string;
  materi_pokok: string;
  alokasi_jp: number;
  dimensi_profil_lulusan: string[];
}

export interface ProtaRowItem {
  semester: string;
  bab: string;
  kode_tp_terkait: string;
  ringkasan_materi: string;
  alokasi_jp: number;
  keterangan: string;
}

export interface PromesRowItem {
  bab_atau_kegiatan: string;
  kode_tp: string;
  alokasi_jp: number;
  distribusi_bulan: Record<string, number[]>;
}

export interface PromesSemesterBlock {
  bulan: string[];
  baris: PromesRowItem[];
}

export interface AnnualPlanDokumen {
  cp_per_semester?: {
    ganjil?: string;
    genap?: string;
  };
  pemetaan_atp?: AtpRowItem[];
  prota?: ProtaRowItem[];
  promes_ganjil?: PromesSemesterBlock;
  promes_genap?: PromesSemesterBlock;
}

export interface GenerateAnnualPlanResponse {
  success?: boolean;
  identitas_terkunci: IdentitasTerkunci;
  app_settings?: AppSettings;
  metadata_tahunan: MetadataTahunan;
  dokumen: AnnualPlanDokumen;
  quota?: QuotaInfo;
  audit_warnings?: string[];
}

export type AssessmentType =
  | 'Asesmen Sumatif Lingkup Materi (Akhir Bab)'
  | 'Asesmen Formatif Bab'
  | 'Latihan Pemantapan Analisis Bab';

export interface KisiKisiItem {
  nomor_soal: number;
  tujuan_pembelajaran: string;
  materi_pokok: string;
  jenis_stimulus: string;
  indikator_soal: string;
  level_kognitif: string;
  taksonomi_bloom: string;
  bentuk_soal: string;
  bobot_skor: number;
}

export interface RekapProporsiAsesmen {
  total_soal: number;
  jumlah_pg: number;
  jumlah_uraian: number;
  lots_count: number;
  lots_pct: number;
  mots_count: number;
  mots_pct: number;
  hots_count: number;
  hots_pct: number;
  skor_maksimal: number;
}

export interface MetadataAsesmen {
  kelas?: string;
  grade_level: number;
  fase?: string;
  subject_area?: string;
  semester?: string;
  tahun_ajaran?: string;
  chapter_title?: string;
  bab?: string;
  cp_text?: string;
  assessment_type?: string;
  jenis_asesmen?: string;
  duration_minutes?: number;
  alokasi_waktu?: string;
  tanggal_dibuat?: string;
  petunjuk_umum?: string[];
}

export interface AssessmentQuestionItem {
  nomor_soal: number;
  bentuk_soal: string;
  level_kognitif?: string;
  taksonomi_bloom?: string;
  jenis_stimulus?: string;
  stimulus: string;
  pertanyaan: string;
  opsi?: {
    A?: string;
    B?: string;
    C?: string;
    D?: string;
  };
  kunci_jawaban: string;
  pembahasan?: string;
  pedoman_penskoran?: string;
  bobot_skor?: number;
}

export interface GenerateAssessmentBlueprintRequest {
  anonymous_mode: boolean;
  subject_area?: string;
  semester?: SemesterType;
  grade_level: 7 | 8 | 9;
  chapter_title: string;
  cp_text: string;
  assessment_type: string;
  pg_count: number;
  essay_count: number;
  duration_minutes: number;
  extra_note: string;
  curriculum_edition?: CurriculumEdition;
}

export interface GenerateAssessmentBlueprintResponse {
  success?: boolean;
  identitas_terkunci: IdentitasTerkunci;
  app_settings?: AppSettings;
  metadata_asesmen: MetadataAsesmen;
  rekap_proporsi?: Partial<RekapProporsiAsesmen>;
  kisi_kisi: KisiKisiItem[];
  audit_warnings?: string[];
}

export interface GenerateAssessmentQuestionsRequest {
  anonymous_mode: boolean;
  subject_area?: string;
  semester?: SemesterType;
  grade_level: 7 | 8 | 9;
  chapter_title: string;
  assessment_type: string;
  kisi_kisi_batch: KisiKisiItem[];
  is_final_batch: boolean;
  total_soal_paket: number;
  extra_note: string;
}

export interface GenerateAssessmentQuestionsResponse {
  success?: boolean;
  items: AssessmentQuestionItem[];
  quota?: QuotaInfo;
  audit_warnings?: string[];
}

export interface FullAssessmentPackage {
  identitas_terkunci: IdentitasTerkunci;
  app_settings?: AppSettings;
  metadata_asesmen: MetadataAsesmen;
  rekap_proporsi: RekapProporsiAsesmen;
  kisi_kisi: KisiKisiItem[];
  items: AssessmentQuestionItem[];
  audit_warnings: string[];
}

export type AdminTab = 'teachers' | 'curriculum' | 'logs' | 'generator';
export type TeacherTab =
  | 'generate'
  | 'annual'
  | 'assessment'
  | 'classrooms'
  | 'school';

export interface ToastMessage {
  id: number;
  type: 'success' | 'error' | 'info';
  text: string;
}

export interface SelectableChapterOption {
  key: string;
  curriculumId: string;
  chapterTitle: string;
  cpText: string;
  elemen: string;
  gradeLevel: 7 | 8 | 9;
  semester: SemesterType;
}
