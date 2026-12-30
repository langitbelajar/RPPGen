import { useCallback, useEffect, useMemo, useRef, useState, type FormEvent } from 'react';
import {
  AlertCircle,
  BookOpen,
  CalendarClock,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardList,
  Edit3,
  Loader2,
  Lock,
  LogOut,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Sparkles,
  Trash2,
  UserCheck,
  UserX,
  Users,
} from 'lucide-react';
import type {
  AdminDashboardResponse,
  AdminTab,
  AppSettings,
  CurriculumEdition,
  CurriculumMasterItem,
  CurriculumMasterPayload,
  SemesterType,
  TeacherAccount,
  TeacherAccountPayload,
  UsageLogItem,
} from '../types';
import {
  SessionExpiredError,
  adminDeleteCurriculum,
  adminDeleteTeacher,
  adminGetDashboard,
  adminResetQuota,
  adminSaveCurriculum,
  adminSaveSettings,
  adminSaveTeacher,
  adminToggleTeacherActive,
} from '../services/api';
import {
  SMP_SUBJECT_OPTIONS,
  formatCpDisplayText,
  formatExpiredDate,
  formatLogTimestamp,
  formatNipDisplay,
  getCurriculumEditionShortLabel,
  normalizeAppSettings,
  normalizeCurriculumEdition,
  normalizeCurriculumList,
  normalizeTeacherList,
  normalizeUsageLogs,
  parseElementBadges,
} from '../utils/helpers';
import { loadSessionFromStorage } from '../utils/storage';
import { AdminTeacherModal } from './AdminTeacherModal';
import { AdminCurriculumModal } from './AdminCurriculumModal';
import { AdminGeneratorTab } from './AdminGeneratorTab';
import { ConfirmDialog } from './ConfirmDialog';
import workspaceBannerBg from '../assets/images/langit_belajar_workspace_banner_1798043672151.jpg';

interface AdminDashboardProps {
  sessionToken: string;
  username: string;
  initialData?: AdminDashboardResponse | null;
  initialError?: string | null;
  onForceLogout: (message: string) => void;
  onLogout: () => void;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

type PendingConfirm =
  | { kind: 'reset_all_quota' }
  | { kind: 'reset_teacher_quota'; teacher: TeacherAccount }
  | { kind: 'delete_teacher'; teacher: TeacherAccount }
  | { kind: 'delete_curriculum'; item: CurriculumMasterItem };

function extractCurriculumFromResponse(
  res: AdminDashboardResponse | null | undefined,
): CurriculumMasterItem[] {
  if (!res) return [];
  const rawList = Array.isArray(res.curriculum)
    ? res.curriculum
    : Array.isArray(res.curriculum_master)
      ? res.curriculum_master
      : [];
  return normalizeCurriculumList(rawList);
}

export function AdminDashboard({
  sessionToken,
  username,
  initialData = null,
  initialError = null,
  onForceLogout,
  onLogout,
  onNotify,
}: AdminDashboardProps) {
  const initialSettings = normalizeAppSettings(initialData?.app_settings);

  const [activeTab, setActiveTab] = useState<AdminTab>('teachers');
  const [isLoading, setIsLoading] = useState(!initialData && !initialError);
  const [isRefreshing, setIsRefreshing] = useState(false);
  const [loadError, setLoadError] = useState<string | null>(initialError);

  // Dashboard data
  const [appSettings, setAppSettings] = useState<AppSettings>(initialSettings);
  const [teachers, setTeachers] = useState<TeacherAccount[]>(() =>
    normalizeTeacherList(initialData?.teachers),
  );
  const [curriculumMaster, setCurriculumMaster] = useState<CurriculumMasterItem[]>(() =>
    extractCurriculumFromResponse(initialData),
  );
  const [usageLogs, setUsageLogs] = useState<UsageLogItem[]>(() =>
    normalizeUsageLogs(initialData?.usage_logs),
  );
  const [serverStats, setServerStats] = useState<{
    total_teachers?: number;
    active_teachers?: number;
    total_generated?: number;
  }>(() => initialData?.stats ?? {});

  // Settings form state
  const [draftSemester, setDraftSemester] = useState<SemesterType>(
    initialSettings.active_semester,
  );
  const [draftAcademicYear, setDraftAcademicYear] = useState(
    initialSettings.academic_year,
  );
  const [isSavingSettings, setIsSavingSettings] = useState(false);

  // Tab 1: Teacher filters & modal
  const [teacherSearch, setTeacherSearch] = useState('');
  const [teacherModalOpen, setTeacherModalOpen] = useState(false);
  const [editingTeacher, setEditingTeacher] = useState<TeacherAccount | null>(null);
  const [busyTeacherId, setBusyTeacherId] = useState<string | null>(null);

  // Tab 2: Curriculum filters & modal (all default to 'ALL')
  const [cpEditionFilter, setCpEditionFilter] = useState<'ALL' | CurriculumEdition>('ALL');
  const [cpSubjectFilter, setCpSubjectFilter] = useState<string>('ALL');
  const [cpGradeFilter, setCpGradeFilter] = useState<'ALL' | '7' | '8' | '9'>('ALL');
  const [cpSemesterFilter, setCpSemesterFilter] = useState<'ALL' | SemesterType>('ALL');
  const [cpModalOpen, setCpModalOpen] = useState(false);
  const [editingCp, setEditingCp] = useState<CurriculumMasterItem | null>(null);
  const [expandedCpIds, setExpandedCpIds] = useState<Record<string, boolean>>({});

  // Tab 3: Usage logs search
  const [logSearch, setLogSearch] = useState('');

  // Confirm dialog
  const [pendingConfirm, setPendingConfirm] = useState<PendingConfirm | null>(null);
  const [isConfirmBusy, setIsConfirmBusy] = useState(false);

  const hydratedInitialRef = useRef(Boolean(initialData || initialError));

  const resolveActiveToken = useCallback((): string => {
    const stored = loadSessionFromStorage();
    return sessionToken || stored?.session_token || '';
  }, [sessionToken]);

  const applyDashboardResponse = useCallback((res: AdminDashboardResponse) => {
    const normalizedSettings = normalizeAppSettings(res.app_settings);
    setAppSettings(normalizedSettings);
    setDraftSemester(normalizedSettings.active_semester);
    setDraftAcademicYear(normalizedSettings.academic_year);
    setTeachers(normalizeTeacherList(res.teachers));
    setCurriculumMaster(extractCurriculumFromResponse(res));
    setUsageLogs(normalizeUsageLogs(res.usage_logs));
    setServerStats(res.stats ?? {});
    setLoadError(null);
  }, []);

  const loadDashboard = useCallback(
    async (silent = false) => {
      const token = resolveActiveToken();
      if (!token) {
        onForceLogout('Sesi tidak ditemukan. Silakan masuk kembali.');
        return;
      }

      if (silent) {
        setIsRefreshing(true);
      } else {
        setIsLoading(true);
      }
      setLoadError(null);

      try {
        const res = await adminGetDashboard(token);
        applyDashboardResponse(res);
      } catch (err) {
        if (err instanceof SessionExpiredError) {
          onForceLogout(err.message);
          return;
        }
        const message =
          err instanceof Error
            ? err.message
            : 'Gagal memuat data Panel Admin dari server.';
        setLoadError(message);
        onNotify('error', message);
      } finally {
        setIsLoading(false);
        setIsRefreshing(false);
      }
    },
    [resolveActiveToken, applyDashboardResponse, onForceLogout, onNotify],
  );

  useEffect(() => {
    if (hydratedInitialRef.current) {
      hydratedInitialRef.current = false;
      return;
    }
    void loadDashboard(false);
  }, [loadDashboard]);

  async function handleSaveSettings(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!draftAcademicYear.trim()) {
      onNotify('error', 'Tahun Ajaran wajib diisi, misalnya 2026/2027.');
      return;
    }
    setIsSavingSettings(true);
    try {
      const token = resolveActiveToken();
      const res = await adminSaveSettings(
        token,
        draftSemester,
        draftAcademicYear.trim(),
      );
      const nextSettings = normalizeAppSettings(
        res.app_settings ?? {
          active_semester: draftSemester,
          academic_year: draftAcademicYear.trim(),
        },
      );
      setAppSettings(nextSettings);
      setDraftSemester(nextSettings.active_semester);
      setDraftAcademicYear(nextSettings.academic_year);
      onNotify(
        'success',
        `Pengaturan terkunci diperbarui: Tahun Ajaran ${nextSettings.academic_year} • Semester ${nextSettings.active_semester}.`,
      );
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error ? err.message : 'Gagal menyimpan pengaturan aktif.',
      );
    } finally {
      setIsSavingSettings(false);
    }
  }

  async function handleSaveTeacher(payload: TeacherAccountPayload) {
    try {
      await adminSaveTeacher(resolveActiveToken(), payload);
      onNotify(
        'success',
        payload.id
          ? `Akun guru ${payload.full_name} berhasil diperbarui.`
          : `Akun guru ${payload.full_name} berhasil ditambahkan.`,
      );
      await loadDashboard(true);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      throw err;
    }
  }

  async function handleToggleActive(teacher: TeacherAccount) {
    setBusyTeacherId(teacher.id);
    try {
      await adminToggleTeacherActive(
        resolveActiveToken(),
        teacher.id,
        !teacher.is_active,
      );
      onNotify(
        'success',
        !teacher.is_active
          ? `Akun ${teacher.full_name} berhasil diaktifkan.`
          : `Akun ${teacher.full_name} dinonaktifkan.`,
      );
      await loadDashboard(true);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error ? err.message : 'Gagal mengubah status akun guru.',
      );
    } finally {
      setBusyTeacherId(null);
    }
  }

  async function handleSaveCurriculum(payload: CurriculumMasterPayload) {
    try {
      await adminSaveCurriculum(resolveActiveToken(), payload);
      onNotify(
        'success',
        payload.id
          ? `CP & Bab ${payload.subject_area} Kelas ${payload.grade_level} diperbarui.`
          : `CP & Bab ${payload.subject_area} Kelas ${payload.grade_level} berhasil ditambahkan.`,
      );
      await loadDashboard(true);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      throw err;
    }
  }

  async function handleConfirmAction() {
    if (!pendingConfirm) return;
    setIsConfirmBusy(true);
    try {
      const token = resolveActiveToken();
      if (pendingConfirm.kind === 'reset_all_quota') {
        await adminResetQuota(token, { reset_all: true });
        onNotify('success', 'Kuota pemakaian seluruh guru berhasil direset ke 0.');
      } else if (pendingConfirm.kind === 'reset_teacher_quota') {
        await adminResetQuota(token, {
          teacher_id: pendingConfirm.teacher.id,
          reset_all: false,
        });
        onNotify(
          'success',
          `Kuota guru ${pendingConfirm.teacher.full_name} berhasil direset.`,
        );
      } else if (pendingConfirm.kind === 'delete_teacher') {
        await adminDeleteTeacher(token, pendingConfirm.teacher.id);
        onNotify(
          'success',
          `Akun guru ${pendingConfirm.teacher.full_name} berhasil dihapus.`,
        );
      } else if (pendingConfirm.kind === 'delete_curriculum') {
        await adminDeleteCurriculum(token, pendingConfirm.item.id);
        onNotify(
          'success',
          `Data CP ${pendingConfirm.item.subject_area} Kelas ${pendingConfirm.item.grade_level} berhasil dihapus.`,
        );
      }
      setPendingConfirm(null);
      await loadDashboard(true);
    } catch (err) {
      if (err instanceof SessionExpiredError) {
        onForceLogout(err.message);
        return;
      }
      onNotify(
        'error',
        err instanceof Error ? err.message : 'Gagal memproses tindakan.',
      );
    } finally {
      setIsConfirmBusy(false);
    }
  }

  // Computed metrics
  const totalTeachers = serverStats.total_teachers ?? teachers.length;
  const activeTeachers =
    serverStats.active_teachers ?? teachers.filter((t) => t.is_active).length;
  const totalGenerated =
    serverStats.total_generated ??
    Math.max(
      usageLogs.length,
      teachers.reduce((sum, t) => sum + (t.quota_used || 0), 0),
    );

  const filteredTeachers = useMemo(() => {
    const q = teacherSearch.trim().toLowerCase();
    if (!q) return teachers;
    return teachers.filter(
      (t) =>
        t.full_name.toLowerCase().includes(q) ||
        t.username.toLowerCase().includes(q) ||
        t.school_name.toLowerCase().includes(q) ||
        t.subject_area.toLowerCase().includes(q),
    );
  }, [teachers, teacherSearch]);

  const subjectFilterOptions = useMemo(() => {
    const set = new Set<string>(SMP_SUBJECT_OPTIONS);
    curriculumMaster.forEach((item) => {
      if (item.subject_area) set.add(item.subject_area);
    });
    return Array.from(set);
  }, [curriculumMaster]);

  const cpEditionCounts = useMemo(() => {
    let cpBaru = 0;
    let cpLama = 0;
    for (const item of curriculumMaster) {
      if (normalizeCurriculumEdition(item.curriculum_edition) === 'cp_lama') {
        cpLama += 1;
      } else {
        cpBaru += 1;
      }
    }
    return { all: curriculumMaster.length, cpBaru, cpLama };
  }, [curriculumMaster]);

  const filteredCurriculum = useMemo(() => {
    return curriculumMaster.filter((item) => {
      if (
        cpEditionFilter !== 'ALL' &&
        normalizeCurriculumEdition(item.curriculum_edition) !== cpEditionFilter
      ) {
        return false;
      }
      if (cpSubjectFilter !== 'ALL' && item.subject_area !== cpSubjectFilter) {
        return false;
      }
      if (
        cpGradeFilter !== 'ALL' &&
        String(item.grade_level) !== String(cpGradeFilter)
      ) {
        return false;
      }
      if (cpSemesterFilter !== 'ALL' && item.semester !== cpSemesterFilter) {
        return false;
      }
      return true;
    });
  }, [curriculumMaster, cpEditionFilter, cpSubjectFilter, cpGradeFilter, cpSemesterFilter]);

  const hasActiveCpFilter =
    cpEditionFilter !== 'ALL' ||
    cpSubjectFilter !== 'ALL' ||
    cpGradeFilter !== 'ALL' ||
    cpSemesterFilter !== 'ALL';

  const filteredLogs = useMemo(() => {
    const q = logSearch.trim().toLowerCase();
    if (!q) return usageLogs;
    return usageLogs.filter(
      (log) =>
        log.teacher_name.toLowerCase().includes(q) ||
        log.school_name.toLowerCase().includes(q) ||
        log.subject_area.toLowerCase().includes(q) ||
        log.chapter_title.toLowerCase().includes(q) ||
        (log.topic_title ?? '').toLowerCase().includes(q),
    );
  }, [usageLogs, logSearch]);

  return (
    <div className="flex min-h-screen flex-col text-slate-900">
      {/* Frosted Glass Top Bar */}
      <header className="glass-header no-print sticky top-0 z-30">
        <div className="mx-auto flex max-w-7xl items-center justify-between gap-4 px-4 py-3.5 sm:px-6 lg:px-8">
          <div className="flex min-w-0 items-center gap-3">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border border-slate-200/90 bg-white p-1 shadow-xs">
              <img
                src="/brand-mark.png"
                alt="Logo Langit Perangkat"
                data-testid="admin-brand-logo"
                className="h-full w-full object-contain"
              />
            </div>
            <div className="min-w-0">
              <h1 className="truncate text-base font-bold tracking-tight text-slate-900 sm:text-lg whitespace-nowrap">
                Langit Perangkat
              </h1>
              <p className="hidden truncate text-[11px] font-medium text-slate-500 sm:block">
                Panel Admin RPPM SMP (Fase D)
              </p>
            </div>
          </div>

          <div className="flex shrink-0 items-center gap-2 sm:gap-2.5">
            <span className="hidden text-xs text-slate-600 md:inline">
              Admin: <strong className="font-semibold text-slate-900">{username}</strong>
            </span>
            <button
              type="button"
              onClick={() => void loadDashboard(true)}
              disabled={isRefreshing || isLoading}
              aria-label="Muat Ulang Data"
              title="Muat Ulang Data"
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300/90 bg-white/85 px-2.5 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-white disabled:opacity-60 whitespace-nowrap sm:px-3.5 sm:text-sm"
            >
              <RefreshCw
                className={`h-4 w-4 ${isRefreshing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span className="hidden sm:inline">Muat Ulang Data</span>
            </button>
            <button
              type="button"
              onClick={onLogout}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300/90 bg-white/85 px-2.5 py-2 text-xs font-semibold text-slate-700 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 whitespace-nowrap sm:px-3.5 sm:text-sm"
            >
              <LogOut className="h-4 w-4" aria-hidden="true" />
              <span>Keluar</span>
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto w-full max-w-7xl flex-1 space-y-6 px-4 py-6 sm:px-6 lg:px-8">
        {/* Banner Error jika admin_get_dashboard gagal */}
        {loadError && (
          <div
            role="alert"
            data-testid="admin-load-error"
            className="flex flex-col gap-3 rounded-2xl border border-red-200 bg-red-50/95 px-4 py-3.5 text-sm text-red-900 shadow-xs sm:flex-row sm:items-center sm:justify-between"
          >
            <div className="flex items-start gap-2.5">
              <AlertCircle
                className="mt-0.5 h-5 w-5 shrink-0 text-red-600"
                aria-hidden="true"
              />
              <div>
                <p className="font-semibold">Gagal memuat data Panel Admin</p>
                <p className="mt-0.5 text-xs text-red-800">{loadError}</p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => void loadDashboard(false)}
              disabled={isLoading || isRefreshing}
              className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-xl border border-red-300 bg-white px-3.5 py-2 text-xs font-semibold text-red-800 transition-colors hover:bg-red-100 whitespace-nowrap"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 ${isRefreshing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span>Coba Muat Ulang</span>
            </button>
          </div>
        )}

        {/* Kartu Pengaturan Tahun Ajaran & Semester Aktif (Terkunci untuk Semua Guru) */}
        <section
          aria-labelledby="locked-settings-heading"
          className="no-print relative overflow-hidden rounded-3xl border border-indigo-900/15 bg-slate-900 p-5 text-white shadow-lg sm:p-6"
        >
          <div
            aria-hidden="true"
            className="pointer-events-none absolute inset-0 bg-cover bg-center opacity-55"
            style={{ backgroundImage: `url(${workspaceBannerBg})` }}
          />
          <div
            aria-hidden="true"
            className="pointer-events-none absolute inset-0 bg-gradient-to-r from-indigo-950/92 via-indigo-950/82 to-slate-900/86"
          />

          <div className="relative z-10 flex flex-col gap-5 lg:flex-row lg:items-center lg:justify-between">
            <div>
              <div className="flex items-center gap-2 text-xs font-semibold text-emerald-300">
                <Lock className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Pengaturan Terkunci untuk Semua Guru</span>
              </div>
              <h2
                id="locked-settings-heading"
                className="mt-1 text-base font-bold text-white sm:text-lg"
              >
                Tahun Ajaran & Semester Aktif
              </h2>
              <p
                data-testid="active-settings-badge"
                className="mt-1 text-xs text-indigo-100/90 sm:text-sm"
              >
                Status aktif saat ini:{' '}
                <strong className="font-semibold text-white tabular-nums">
                  Tahun Ajaran {appSettings.academic_year} • Semester {appSettings.active_semester}
                </strong>
              </p>
            </div>

            <form
              onSubmit={handleSaveSettings}
              className="flex flex-col gap-3 rounded-2xl border border-white/18 bg-white/12 p-3.5 backdrop-blur-md sm:flex-row sm:flex-wrap sm:items-end"
            >
              <div>
                <span className="mb-1.5 block text-xs font-semibold text-indigo-100">
                  Semester Aktif
                </span>
                <div
                  role="radiogroup"
                  aria-label="Pilih semester aktif"
                  className="inline-flex rounded-xl bg-slate-950/45 p-1"
                >
                  {(['Ganjil', 'Genap'] as const).map((sem) => (
                    <button
                      key={sem}
                      type="button"
                      role="radio"
                      aria-checked={draftSemester === sem}
                      onClick={() => setDraftSemester(sem)}
                      className={`rounded-lg px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap sm:text-sm ${
                        draftSemester === sem
                          ? 'bg-white text-indigo-950 shadow-xs'
                          : 'text-indigo-100 hover:text-white'
                      }`}
                    >
                      {sem}
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label
                  htmlFor="admin-academic-year"
                  className="mb-1.5 block text-xs font-semibold text-indigo-100"
                >
                  Tahun Ajaran
                </label>
                <input
                  id="admin-academic-year"
                  type="text"
                  required
                  value={draftAcademicYear}
                  onChange={(e) => setDraftAcademicYear(e.target.value)}
                  placeholder="2026/2027"
                  className="block w-full rounded-xl border border-white/25 bg-white/95 px-3.5 py-2 text-sm tabular-nums text-slate-900 focus:border-emerald-400 focus:bg-white focus:outline-none focus:ring-2 focus:ring-emerald-400/25 sm:w-40"
                />
              </div>

              <button
                type="submit"
                disabled={isSavingSettings}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-500 px-4 py-2.5 text-sm font-semibold text-slate-950 transition-colors hover:bg-emerald-400 disabled:opacity-60 whitespace-nowrap"
              >
                {isSavingSettings ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    <span>Menyimpan...</span>
                  </>
                ) : (
                  <>
                    <CheckCircle2 className="h-4 w-4" aria-hidden="true" />
                    <span>Simpan & Kunci Pengaturan</span>
                  </>
                )}
              </button>
            </form>
          </div>
        </section>

        {/* 4 Main Admin Tabs */}
        <nav
          role="tablist"
          aria-label="Navigasi utama Panel Admin"
          className="glass-panel-subtle no-print flex gap-1 overflow-x-auto rounded-2xl p-1.5"
        >
          {[
            {
              id: 'teachers' as const,
              label: 'Kelola Akun & Identitas Guru',
              count: teachers.length as number | null,
              icon: Users,
            },
            {
              id: 'curriculum' as const,
              label: 'Master CP & Daftar Bab Semua Mapel',
              count: curriculumMaster.length as number | null,
              icon: BookOpen,
            },
            {
              id: 'logs' as const,
              label: 'Log Pemakaian',
              count: usageLogs.length as number | null,
              icon: ClipboardList,
            },
            {
              id: 'generator' as const,
              label: 'Generator Perangkat (Admin)',
              count: null as number | null,
              icon: Sparkles,
            },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                data-testid={`admin-tab-${tab.id}`}
                aria-selected={active}
                onClick={() => setActiveTab(tab.id)}
                className={`inline-flex shrink-0 items-center gap-2 rounded-xl px-4 py-2.5 text-sm font-semibold transition-colors duration-75 whitespace-nowrap ${
                  active
                    ? 'bg-indigo-900 text-white shadow-sm'
                    : 'text-slate-700 hover:bg-white/70 hover:text-indigo-950'
                }`}
              >
                <Icon className="h-4 w-4" aria-hidden="true" />
                <span>{tab.label}</span>
                {tab.count !== null && (
                  <span
                    className={`text-xs font-medium tabular-nums ${
                      active ? 'text-emerald-300' : 'text-slate-500'
                    }`}
                  >
                    ({tab.count})
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        {isLoading ? (
          <div className="glass-panel flex flex-col items-center justify-center rounded-2xl py-16 text-slate-600">
            <Loader2 className="h-7 w-7 animate-spin text-indigo-800" aria-hidden="true" />
            <p className="mt-3 text-sm font-medium">Memuat data Panel Admin...</p>
          </div>
        ) : (
          <>
            {/* =====================================================
             * TAB ADMIN 1: KELOLA AKUN & IDENTITAS GURU
             * ===================================================== */}
            {activeTab === 'teachers' && (
              <div className="animate-fade-in space-y-5">
                {/* Summary Metrics Strip */}
                <div className="glass-panel grid grid-cols-1 divide-y divide-slate-200/80 rounded-2xl sm:grid-cols-3 sm:divide-x sm:divide-y-0">
                  <div className="px-5 py-4">
                    <p className="text-xs font-medium text-slate-600">Total Guru</p>
                    <p
                      data-testid="stat-total-teachers"
                      className="mt-1 text-2xl font-bold tabular-nums text-slate-900"
                    >
                      {totalTeachers}
                    </p>
                  </div>
                  <div className="px-5 py-4">
                    <p className="text-xs font-medium text-slate-600">Guru Aktif</p>
                    <p
                      data-testid="stat-active-teachers"
                      className="mt-1 text-2xl font-bold tabular-nums text-emerald-700"
                    >
                      {activeTeachers}
                    </p>
                  </div>
                  <div className="px-5 py-4">
                    <p className="text-xs font-medium text-slate-600">Total RPPM Dibuat</p>
                    <p
                      data-testid="stat-total-rppm"
                      className="mt-1 text-2xl font-bold tabular-nums text-indigo-900"
                    >
                      {totalGenerated}
                    </p>
                  </div>
                </div>

                {/* Search & Action Toolbar */}
                <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
                  <div className="relative flex-1 sm:max-w-md">
                    <Search
                      className="pointer-events-none absolute left-3.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
                      aria-hidden="true"
                    />
                    <input
                      type="search"
                      aria-label="Cari guru berdasarkan nama, sekolah, atau mapel"
                      value={teacherSearch}
                      onChange={(e) => setTeacherSearch(e.target.value)}
                      placeholder="Cari nama guru, username, sekolah, atau mapel..."
                      className="block w-full rounded-xl border border-slate-300/90 bg-white/90 py-2.5 pl-10 pr-4 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                    />
                  </div>

                  <div className="flex flex-wrap items-center gap-2.5">
                    <button
                      type="button"
                      onClick={() => setPendingConfirm({ kind: 'reset_all_quota' })}
                      className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300/90 bg-white/85 px-4 py-2.5 text-sm font-semibold text-slate-700 transition-colors hover:bg-white whitespace-nowrap"
                    >
                      <RotateCcw className="h-4 w-4" aria-hidden="true" />
                      <span>Reset Kuota Semua Guru</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setEditingTeacher(null);
                        setTeacherModalOpen(true);
                      }}
                      className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-900 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-indigo-800 whitespace-nowrap"
                    >
                      <Plus className="h-4 w-4" aria-hidden="true" />
                      <span>Tambah Akun Guru</span>
                    </button>
                  </div>
                </div>

                {/* Teachers Table */}
                <div className="glass-panel overflow-hidden rounded-2xl">
                  {filteredTeachers.length === 0 ? (
                    <div className="px-6 py-12 text-center">
                      <p className="text-sm font-semibold text-slate-800">
                        {teachers.length === 0
                          ? 'Belum ada akun guru yang terdaftar.'
                          : 'Tidak ada akun guru yang sesuai pencarian.'}
                      </p>
                      <p className="mt-1 text-xs text-slate-500">
                        Klik tombol &ldquo;Tambah Akun Guru&rdquo; untuk mendaftarkan guru beserta identitas sekolahnya.
                      </p>
                    </div>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="min-w-full divide-y divide-slate-200/80 text-left text-sm">
                        <thead className="bg-slate-50/80 text-xs font-semibold text-slate-600">
                          <tr>
                            <th scope="col" className="px-4 py-3.5">
                              Username & Status
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Guru & Mata Pelajaran
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Sekolah & Kepala Sekolah
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Kuota & Masa Berlaku
                            </th>
                            <th scope="col" className="px-4 py-3.5 text-right">
                              Aksi
                            </th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100/90 bg-white/75">
                          {filteredTeachers.map((teacher) => {
                            const isBusy = busyTeacherId === teacher.id;
                            return (
                              <tr
                                key={teacher.id}
                                className="transition-colors hover:bg-indigo-50/35"
                              >
                                <td className="px-4 py-3.5 align-top">
                                  <p className="font-semibold text-slate-900">
                                    {teacher.username}
                                  </p>
                                  <p
                                    className={`mt-1 inline-flex items-center gap-1 text-xs font-semibold ${
                                      teacher.is_active
                                        ? 'text-emerald-700'
                                        : 'text-red-600'
                                    }`}
                                  >
                                    {teacher.is_active ? (
                                      <UserCheck className="h-3.5 w-3.5" aria-hidden="true" />
                                    ) : (
                                      <UserX className="h-3.5 w-3.5" aria-hidden="true" />
                                    )}
                                    <span>{teacher.is_active ? 'Aktif' : 'Nonaktif'}</span>
                                  </p>
                                </td>

                                <td className="px-4 py-3.5 align-top">
                                  <p className="font-semibold text-slate-900">
                                    {teacher.full_name}
                                  </p>
                                  <p className="mt-0.5 text-xs tabular-nums text-slate-600">
                                    {formatNipDisplay(teacher.nip_type, teacher.nip)}
                                  </p>
                                  <p className="mt-0.5 text-xs font-medium text-indigo-800">
                                    {teacher.subject_area}
                                  </p>
                                </td>

                                <td className="px-4 py-3.5 align-top">
                                  <p className="font-medium text-slate-900">
                                    {teacher.school_name}
                                  </p>
                                  <p className="mt-0.5 text-xs text-slate-600">
                                    Kepsek: {teacher.principal_name}
                                  </p>
                                  <p className="mt-0.5 text-xs tabular-nums text-slate-500">
                                    {formatNipDisplay(
                                      teacher.principal_nip_type,
                                      teacher.principal_nip,
                                    )}
                                  </p>
                                </td>

                                <td className="px-4 py-3.5 align-top">
                                  <p className="font-semibold tabular-nums text-slate-900">
                                    {teacher.quota_used} / {teacher.quota_limit}
                                  </p>
                                  <p className="mt-1 inline-flex items-center gap-1 text-xs text-slate-500">
                                    <CalendarClock className="h-3.5 w-3.5" aria-hidden="true" />
                                    <span>{formatExpiredDate(teacher.expired_at)}</span>
                                  </p>
                                </td>

                                <td className="px-4 py-3.5 align-top">
                                  <div className="flex flex-wrap items-center justify-end gap-1.5">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setEditingTeacher(teacher);
                                        setTeacherModalOpen(true);
                                      }}
                                      aria-label={`Edit guru ${teacher.full_name}`}
                                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-indigo-300 hover:text-indigo-900 whitespace-nowrap"
                                    >
                                      <Edit3 className="h-3.5 w-3.5" aria-hidden="true" />
                                      <span>Edit</span>
                                    </button>
                                    <button
                                      type="button"
                                      disabled={isBusy}
                                      onClick={() => void handleToggleActive(teacher)}
                                      aria-label={`${teacher.is_active ? 'Nonaktifkan' : 'Aktifkan'} guru ${teacher.full_name}`}
                                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-amber-300 hover:bg-amber-50 hover:text-amber-800 disabled:opacity-50 whitespace-nowrap"
                                    >
                                      {teacher.is_active ? 'Nonaktifkan' : 'Aktifkan'}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setPendingConfirm({
                                          kind: 'reset_teacher_quota',
                                          teacher,
                                        })
                                      }
                                      aria-label={`Reset kuota ${teacher.full_name}`}
                                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-emerald-300 hover:bg-emerald-50 hover:text-emerald-800 whitespace-nowrap"
                                    >
                                      <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                                      <span>Reset Kuota</span>
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setPendingConfirm({
                                          kind: 'delete_teacher',
                                          teacher,
                                        })
                                      }
                                      aria-label={`Hapus guru ${teacher.full_name}`}
                                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-red-600 transition-colors hover:border-red-200 hover:bg-red-50 whitespace-nowrap"
                                    >
                                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                                      <span>Hapus</span>
                                    </button>
                                  </div>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* =====================================================
             * TAB ADMIN 2: MASTER CP & DAFTAR BAB SEMUA MAPEL
             * ===================================================== */}
            {activeTab === 'curriculum' && (
              <div className="animate-fade-in space-y-5">
                {/* 3-Button Edition Filter Pills */}
                <div
                  role="group"
                  aria-label="Filter edisi kurikulum Master CP"
                  data-testid="admin-cp-edition-filter"
                  className="flex flex-wrap items-center gap-2"
                >
                  {(
                    [
                      {
                        id: 'ALL' as const,
                        label: 'Semua',
                        count: cpEditionCounts.all,
                        testId: 'cp-edition-filter-all',
                        activeClass: 'bg-slate-900 text-white border-slate-900',
                      },
                      {
                        id: 'cp_baru' as const,
                        label: 'CP Baru (2023–2026)',
                        count: cpEditionCounts.cpBaru,
                        testId: 'cp-edition-filter-cp-baru',
                        activeClass: 'bg-indigo-600 text-white border-indigo-600',
                      },
                      {
                        id: 'cp_lama' as const,
                        label: 'CP Lama (2021)',
                        count: cpEditionCounts.cpLama,
                        testId: 'cp-edition-filter-cp-lama',
                        activeClass: 'bg-amber-600 text-white border-amber-600',
                      },
                    ] as const
                  ).map((opt) => {
                    const active = cpEditionFilter === opt.id;
                    return (
                      <button
                        key={opt.id}
                        type="button"
                        data-testid={opt.testId}
                        aria-pressed={active}
                        onClick={() => setCpEditionFilter(opt.id)}
                        className={`inline-flex items-center gap-1.5 rounded-xl border px-3.5 py-2 text-xs font-bold transition-all cursor-pointer whitespace-nowrap sm:text-sm ${
                          active
                            ? `${opt.activeClass} shadow-xs`
                            : 'border-slate-300/90 bg-white/90 text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                        }`}
                      >
                        <span>{opt.label}</span>
                        <span
                          className={`rounded-md px-1.5 py-0.5 text-[11px] font-semibold tabular-nums ${
                            active
                              ? 'bg-white/20 text-white'
                              : 'bg-slate-100 text-slate-600'
                          }`}
                        >
                          {opt.count}
                        </span>
                      </button>
                    );
                  })}
                </div>

                {/* Filter Bar */}
                <div className="glass-panel flex flex-col gap-3 rounded-2xl p-4 lg:flex-row lg:items-end lg:justify-between">
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3 lg:flex-1 lg:max-w-3xl">
                    <div>
                      <label
                        htmlFor="filter-cp-subject"
                        className="mb-1 block text-xs font-semibold text-slate-600"
                      >
                        Mata Pelajaran
                      </label>
                      <select
                        id="filter-cp-subject"
                        value={cpSubjectFilter}
                        onChange={(e) => setCpSubjectFilter(e.target.value)}
                        className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3 py-2 text-sm text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none"
                      >
                        <option value="ALL">Semua</option>
                        {subjectFilterOptions.map((subj) => (
                          <option key={subj} value={subj}>
                            {subj}
                          </option>
                        ))}
                      </select>
                    </div>

                    <div>
                      <label
                        htmlFor="filter-cp-grade"
                        className="mb-1 block text-xs font-semibold text-slate-600"
                      >
                        Kelas
                      </label>
                      <select
                        id="filter-cp-grade"
                        value={cpGradeFilter}
                        onChange={(e) => {
                          const val = e.target.value;
                          if (val === '7' || val === '8' || val === '9') {
                            setCpGradeFilter(val);
                          } else {
                            setCpGradeFilter('ALL');
                          }
                        }}
                        className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3 py-2 text-sm text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none"
                      >
                        <option value="ALL">Semua</option>
                        <option value="7">Kelas 7</option>
                        <option value="8">Kelas 8</option>
                        <option value="9">Kelas 9</option>
                      </select>
                    </div>

                    <div>
                      <label
                        htmlFor="filter-cp-semester"
                        className="mb-1 block text-xs font-semibold text-slate-600"
                      >
                        Semester
                      </label>
                      <select
                        id="filter-cp-semester"
                        value={cpSemesterFilter}
                        onChange={(e) =>
                          setCpSemesterFilter(
                            e.target.value === 'ALL'
                              ? 'ALL'
                              : (e.target.value as SemesterType),
                          )
                        }
                        className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3 py-2 text-sm text-slate-900 focus:border-indigo-700 focus:bg-white focus:outline-none"
                      >
                        <option value="ALL">Semua</option>
                        <option value="Ganjil">Ganjil</option>
                        <option value="Genap">Genap</option>
                      </select>
                    </div>
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setEditingCp(null);
                      setCpModalOpen(true);
                    }}
                    className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-xl bg-indigo-900 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-indigo-800 whitespace-nowrap"
                  >
                    <Plus className="h-4 w-4" aria-hidden="true" />
                    <span>Tambah CP & Bab</span>
                  </button>
                </div>

                {/* Count Summary Strip */}
                <div className="flex flex-wrap items-center justify-between gap-2 px-1">
                  <p
                    data-testid="cp-count-summary"
                    className="text-xs font-medium text-slate-600 tabular-nums sm:text-sm"
                  >
                    Menampilkan{' '}
                    <strong className="font-semibold text-slate-900">
                      {filteredCurriculum.length}
                    </strong>{' '}
                    dari{' '}
                    <strong className="font-semibold text-slate-900">
                      {curriculumMaster.length}
                    </strong>{' '}
                    data CP
                  </p>
                  {hasActiveCpFilter && (
                    <button
                      type="button"
                      onClick={() => {
                        setCpEditionFilter('ALL');
                        setCpSubjectFilter('ALL');
                        setCpGradeFilter('ALL');
                        setCpSemesterFilter('ALL');
                      }}
                      className="text-xs font-semibold text-indigo-800 hover:text-indigo-950 hover:underline"
                    >
                      Tampilkan semua filter
                    </button>
                  )}
                </div>

                {/* Curriculum Cards */}
                {filteredCurriculum.length === 0 ? (
                  <div className="glass-panel rounded-2xl px-6 py-12 text-center">
                    <p className="text-sm font-semibold text-slate-800">
                      {curriculumMaster.length === 0
                        ? 'Belum ada data Master CP & Bab di database.'
                        : 'Tidak ada data Master CP & Bab untuk filter yang dipilih.'}
                    </p>
                    <p className="mt-1 text-xs text-slate-500">
                      {curriculumMaster.length === 0
                        ? 'Klik "Tambah CP & Bab" untuk mengisi Capaian Pembelajaran beserta daftar Bab bagi guru.'
                        : 'Ubah pilihan filter di atas atau klik "Tampilkan semua filter" untuk melihat seluruh data CP.'}
                    </p>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                    {filteredCurriculum.map((item) => {
                      const chapters = Array.isArray(item.chapters) ? item.chapters : [];
                      const elementBadges = parseElementBadges(item.elemen);
                      const formattedCp = formatCpDisplayText(item.cp_text);
                      const isExpanded = Boolean(expandedCpIds[item.id]);
                      const canToggleExpand =
                        formattedCp.length > 160 || formattedCp.split('\n').length > 2;
                      return (
                        <article
                          key={item.id}
                          data-testid={`cp-card-${item.id}`}
                          className="glass-panel flex flex-col justify-between rounded-2xl p-5 transition-colors hover:border-indigo-200"
                        >
                          <div>
                            <div className="flex items-start justify-between gap-3">
                              <div className="min-w-0">
                                <div className="flex flex-wrap items-center gap-1.5 text-xs font-semibold text-slate-600">
                                  <span
                                    data-testid={`cp-card-edition-${item.id}`}
                                    className={`inline-flex items-center rounded-md border px-2 py-0.5 text-[11px] font-bold ${
                                      normalizeCurriculumEdition(item.curriculum_edition) ===
                                      'cp_lama'
                                        ? 'border-amber-200 bg-amber-50 text-amber-800'
                                        : 'border-emerald-200 bg-emerald-50 text-emerald-800'
                                    }`}
                                  >
                                    {getCurriculumEditionShortLabel(item.curriculum_edition)}
                                  </span>
                                  <span className="text-indigo-900">{item.subject_area}</span>
                                  <span aria-hidden="true" className="text-slate-300">
                                    ·
                                  </span>
                                  <span>Kelas {item.grade_level}</span>
                                  <span aria-hidden="true" className="text-slate-300">
                                    ·
                                  </span>
                                  <span className="text-emerald-700">
                                    Semester {item.semester}
                                  </span>
                                </div>
                                {elementBadges.length > 0 && (
                                  <div className="mt-2 flex flex-wrap gap-1.5">
                                    {elementBadges.map((badge) => (
                                      <span
                                        key={badge}
                                        className="inline-flex items-center rounded-md border border-indigo-200/80 bg-indigo-50/80 px-2 py-0.5 text-[11px] font-medium text-indigo-900"
                                      >
                                        {badge}
                                      </span>
                                    ))}
                                  </div>
                                )}
                              </div>

                              <div className="flex shrink-0 items-center gap-1.5">
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingCp(item);
                                    setCpModalOpen(true);
                                  }}
                                  aria-label={`Edit CP ${item.subject_area} Kelas ${item.grade_level}`}
                                  className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white/90 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-indigo-300 hover:text-indigo-900 whitespace-nowrap"
                                >
                                  <Edit3 className="h-3.5 w-3.5" aria-hidden="true" />
                                  <span>Edit</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() =>
                                    setPendingConfirm({
                                      kind: 'delete_curriculum',
                                      item,
                                    })
                                  }
                                  aria-label={`Hapus CP ${item.subject_area} Kelas ${item.grade_level}`}
                                  className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white/90 px-2.5 py-1.5 text-xs font-medium text-red-600 hover:border-red-200 hover:bg-red-50 whitespace-nowrap"
                                >
                                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                                  <span>Hapus</span>
                                </button>
                              </div>
                            </div>

                            <div className="mt-3">
                              <p
                                data-testid={`cp-card-text-${item.id}`}
                                className={`whitespace-pre-line text-xs leading-relaxed text-slate-700 sm:text-[13px] ${
                                  isExpanded ? '' : 'line-clamp-3'
                                }`}
                              >
                                {formattedCp}
                              </p>
                              {canToggleExpand && (
                                <button
                                  type="button"
                                  data-testid={`cp-card-toggle-${item.id}`}
                                  aria-expanded={isExpanded}
                                  onClick={() =>
                                    setExpandedCpIds((prev) => ({
                                      ...prev,
                                      [item.id]: !prev[item.id],
                                    }))
                                  }
                                  className="mt-1.5 inline-flex items-center gap-1 text-xs font-semibold text-indigo-800 hover:text-indigo-950"
                                >
                                  <span>{isExpanded ? 'Ringkas' : 'Selengkapnya'}</span>
                                  {isExpanded ? (
                                    <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
                                  ) : (
                                    <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                                  )}
                                </button>
                              )}
                            </div>

                            <div className="mt-4 border-t border-slate-200/70 pt-3">
                              <p className="text-xs font-semibold text-slate-600">
                                Daftar Bab ({chapters.length}):
                              </p>
                              {chapters.length > 0 ? (
                                <ol className="mt-2 space-y-1.5 text-xs text-slate-800">
                                  {chapters.map((ch, idx) => (
                                    <li key={`${ch}-${idx}`} className="flex items-start gap-2">
                                      <span className="font-semibold tabular-nums text-indigo-800">
                                        {idx + 1}.
                                      </span>
                                      <span>{ch}</span>
                                    </li>
                                  ))}
                                </ol>
                              ) : (
                                <p className="mt-1 text-xs text-slate-400">Belum ada Bab.</p>
                              )}
                            </div>
                          </div>
                        </article>
                      );
                    })}
                  </div>
                )}
              </div>
            )}

            {/* =====================================================
             * TAB ADMIN 3: LOG PEMAKAIAN
             * ===================================================== */}
            {activeTab === 'logs' && (
              <div className="animate-fade-in space-y-4">
                <div className="relative max-w-md">
                  <Search
                    className="pointer-events-none absolute left-3.5 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
                    aria-hidden="true"
                  />
                  <input
                    type="search"
                    aria-label="Cari log pemakaian"
                    value={logSearch}
                    onChange={(e) => setLogSearch(e.target.value)}
                    placeholder="Cari nama guru, sekolah, atau judul bab/topik..."
                    className="block w-full rounded-xl border border-slate-300/90 bg-white/90 py-2.5 pl-10 pr-4 text-sm text-slate-900 placeholder:text-slate-400 focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15"
                  />
                </div>

                <div className="glass-panel overflow-hidden rounded-2xl">
                  {filteredLogs.length === 0 ? (
                    <div className="px-6 py-12 text-center">
                      <p className="text-sm font-semibold text-slate-800">
                        {usageLogs.length === 0
                          ? 'Belum ada riwayat pembuatan RPPM.'
                          : 'Tidak ada log pemakaian yang cocok dengan pencarian.'}
                      </p>
                    </div>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="min-w-full divide-y divide-slate-200/80 text-left text-sm">
                        <thead className="bg-slate-50/80 text-xs font-semibold text-slate-600">
                          <tr>
                            <th scope="col" className="px-4 py-3.5">
                              Tanggal & Waktu
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Nama Guru
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Nama Sekolah
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Mata Pelajaran
                            </th>
                            <th scope="col" className="px-4 py-3.5">
                              Pertemuan & Bab / Topik
                            </th>
                            <th scope="col" className="px-4 py-3.5 text-right">
                              Alokasi JP
                            </th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100/90 bg-white/75">
                          {filteredLogs.map((log) => (
                            <tr key={log.id} className="hover:bg-indigo-50/35">
                              <td className="px-4 py-3.5 text-xs tabular-nums text-slate-600 whitespace-nowrap">
                                {formatLogTimestamp(log.created_at)}
                              </td>
                              <td className="px-4 py-3.5 font-medium text-slate-900">
                                {log.teacher_name}
                              </td>
                              <td className="px-4 py-3.5 text-slate-700">
                                {log.school_name}
                              </td>
                              <td className="px-4 py-3.5 font-medium text-indigo-800">
                                {log.subject_area}
                              </td>
                              <td className="px-4 py-3.5">
                                <p className="font-medium text-slate-900">
                                  {log.meeting_info ? `${log.meeting_info} · ` : ''}
                                  {log.chapter_title}
                                </p>
                                {log.topic_title &&
                                  log.topic_title !== log.chapter_title && (
                                    <p className="mt-0.5 text-xs text-slate-500">
                                      Fokus: {log.topic_title}
                                    </p>
                                  )}
                              </td>
                              <td className="px-4 py-3.5 text-right font-semibold tabular-nums text-slate-900 whitespace-nowrap">
                                {log.allocated_jp} JP
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            )}
            {/* =====================================================
             * TAB ADMIN 4: GENERATOR PERANGKAT (MODE ADMIN — TANPA IDENTITAS)
             * ===================================================== */}
            {activeTab === 'generator' && (
              <AdminGeneratorTab
                sessionToken={resolveActiveToken()}
                curriculum={curriculumMaster}
                appSettings={appSettings}
                onForceLogout={onForceLogout}
                onNotify={onNotify}
              />
            )}
          </>
        )}
      </main>

      <footer className="glass-header no-print border-t border-slate-200/80 py-4 text-center text-xs text-slate-600">
        Langit Perangkat · Panel Admin RPPM SMP (Fase D)
      </footer>

      {/* Modals */}
      {teacherModalOpen && (
        <AdminTeacherModal
          initialTeacher={editingTeacher}
          onClose={() => {
            setTeacherModalOpen(false);
            setEditingTeacher(null);
          }}
          onSave={handleSaveTeacher}
        />
      )}

      {cpModalOpen && (
        <AdminCurriculumModal
          initialItem={editingCp}
          defaultSemester={appSettings.active_semester}
          onClose={() => {
            setCpModalOpen(false);
            setEditingCp(null);
          }}
          onSave={handleSaveCurriculum}
        />
      )}

      {pendingConfirm && (
        <ConfirmDialog
          title={
            pendingConfirm.kind === 'reset_all_quota'
              ? 'Reset Kuota Semua Guru?'
              : pendingConfirm.kind === 'reset_teacher_quota'
                ? `Reset Kuota ${pendingConfirm.teacher.full_name}?`
                : pendingConfirm.kind === 'delete_teacher'
                  ? `Hapus Akun ${pendingConfirm.teacher.full_name}?`
                  : `Hapus Data CP ${pendingConfirm.item.subject_area}?`
          }
          description={
            pendingConfirm.kind === 'reset_all_quota'
              ? 'Pemakaian kuota seluruh akun guru akan dikembalikan ke 0. Tindakan ini tidak menghapus akun guru.'
              : pendingConfirm.kind === 'reset_teacher_quota'
                ? `Jumlah kuota terpakai milik ${pendingConfirm.teacher.full_name} akan dikembalikan ke 0.`
                : pendingConfirm.kind === 'delete_teacher'
                  ? `Akun guru "${pendingConfirm.teacher.username}" beserta profil rombelnya akan dihapus permanen.`
                  : `CP dan seluruh daftar Bab untuk ${pendingConfirm.item.subject_area} Kelas ${pendingConfirm.item.grade_level} (${pendingConfirm.item.semester}) akan dihapus.`
          }
          confirmLabel={
            pendingConfirm.kind === 'reset_all_quota' ||
            pendingConfirm.kind === 'reset_teacher_quota'
              ? 'Ya, Reset Kuota'
              : 'Ya, Hapus'
          }
          variant={
            pendingConfirm.kind === 'reset_all_quota' ||
            pendingConfirm.kind === 'reset_teacher_quota'
              ? 'primary'
              : 'danger'
          }
          isLoading={isConfirmBusy}
          onCancel={() => setPendingConfirm(null)}
          onConfirm={() => void handleConfirmAction()}
        />
      )}
    </div>
  );
}
