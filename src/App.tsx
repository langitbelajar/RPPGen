import { useCallback, useRef, useState } from 'react';
import type {
  AdminDashboardResponse,
  StoredSession,
  TeacherStoredSession,
  ToastMessage,
} from './types';
import {
  SessionExpiredError,
  adminGetDashboard,
  loginAccount,
} from './services/api';
import {
  normalizeAppSettings,
  normalizeClassroom,
  normalizeCurriculumEdition,
  normalizeCurriculumList,
  normalizeIdentitas,
  normalizeQuota,
  normalizeSchoolProfile,
} from './utils/helpers';
import {
  clearSessionFromStorage,
  loadSessionFromStorage,
  saveSessionToStorage,
} from './utils/storage';
import { LoginPage } from './components/LoginPage';
import { AdminDashboard } from './components/AdminDashboard';
import { TeacherWorkspace } from './components/TeacherWorkspace';
import { ToastContainer } from './components/ToastContainer';

export default function App() {
  const [session, setSession] = useState<StoredSession | null>(() =>
    loadSessionFromStorage(),
  );
  const [initialAdminData, setInitialAdminData] =
    useState<AdminDashboardResponse | null>(null);
  const [initialAdminError, setInitialAdminError] = useState<string | null>(null);
  const [loginError, setLoginError] = useState<string | null>(null);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const toastIdRef = useRef(1);

  const pushToast = useCallback((type: ToastMessage['type'], text: string) => {
    const id = toastIdRef.current++;
    setToasts((prev) => [...prev, { id, type, text }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((item) => item.id !== id));
    }, 4500);
  }, []);

  const dismissToast = useCallback((id: number) => {
    setToasts((prev) => prev.filter((item) => item.id !== id));
  }, []);

  const handleForceLogout = useCallback((message: string) => {
    clearSessionFromStorage();
    setInitialAdminData(null);
    setInitialAdminError(null);
    setToasts([]);
    setSession(null);
    setLoginError(message);
  }, []);

  const handleManualLogout = useCallback(() => {
    clearSessionFromStorage();
    setInitialAdminData(null);
    setInitialAdminError(null);
    setToasts([]);
    setSession(null);
    setLoginError(null);
  }, []);

  const handleUpdateTeacherSession = useCallback(
    (updater: (prev: TeacherStoredSession) => TeacherStoredSession) => {
      setSession((prev) => {
        if (!prev || prev.role !== 'teacher') return prev;
        const next = updater(prev);
        saveSessionToStorage(next);
        return next;
      });
    },
    [],
  );

  async function handleUnifiedLogin(username: string, password: string) {
    const res = await loginAccount(username, password);
    if (!res.session_token) {
      throw new Error('Token sesi tidak ditemukan pada respons server.');
    }

    if (res.role === 'admin') {
      const token = res.session_token;
      const adminSession: StoredSession = {
        role: 'admin',
        session_token: token,
        username: res.username || username.trim(),
      };
      saveSessionToStorage(adminSession);

      // Immediately fetch admin_get_dashboard using the freshly issued token directly
      let prefetchedData: AdminDashboardResponse | null = null;
      let prefetchError: string | null = null;
      try {
        prefetchedData = await adminGetDashboard(token);
      } catch (err) {
        if (err instanceof SessionExpiredError) {
          handleForceLogout(err.message);
          throw err;
        }
        prefetchError =
          err instanceof Error
            ? err.message
            : 'Gagal memuat data Panel Admin dari server.';
      }

      setInitialAdminData(prefetchedData);
      setInitialAdminError(prefetchError);
      setSession(adminSession);
      setLoginError(null);
      return;
    }

    const normalizedProfile = normalizeSchoolProfile(res.school_profile);
    const resolvedEdition = normalizeCurriculumEdition(
      res.curriculum_edition ?? normalizedProfile.curriculum_edition,
    );
    const teacherSession: TeacherStoredSession = {
      role: 'teacher',
      session_token: res.session_token,
      username: res.username || username.trim(),
      identitas_terkunci: normalizeIdentitas(res.identitas_terkunci),
      app_settings: normalizeAppSettings(res.app_settings),
      quota: normalizeQuota(res.quota),
      school_profile: {
        ...normalizedProfile,
        curriculum_edition: resolvedEdition,
      },
      classrooms: Array.isArray(res.classrooms)
        ? res.classrooms.map((c) => normalizeClassroom(c))
        : [],
      curriculum: normalizeCurriculumList(res.curriculum),
      curriculum_edition: resolvedEdition,
    };
    saveSessionToStorage(teacherSession);
    setInitialAdminData(null);
    setInitialAdminError(null);
    setSession(teacherSession);
    setLoginError(null);
  }

  return (
    <>
      {!session && (
        <LoginPage
          onLogin={handleUnifiedLogin}
          externalError={loginError}
          onClearExternalError={() => setLoginError(null)}
        />
      )}

      {session?.role === 'admin' && (
        <AdminDashboard
          sessionToken={session.session_token}
          username={session.username}
          initialData={initialAdminData}
          initialError={initialAdminError}
          onForceLogout={handleForceLogout}
          onLogout={handleManualLogout}
          onNotify={pushToast}
        />
      )}

      {session?.role === 'teacher' && (
        <TeacherWorkspace
          session={session}
          onUpdateSession={handleUpdateTeacherSession}
          onForceLogout={handleForceLogout}
          onLogout={handleManualLogout}
          onNotify={pushToast}
        />
      )}

      <ToastContainer toasts={toasts} onDismiss={dismissToast} />
    </>
  );
}
