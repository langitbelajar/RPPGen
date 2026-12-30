import type { StoredSession } from '../types';
import {
  normalizeAppSettings,
  normalizeClassroom,
  normalizeCurriculumList,
  normalizeIdentitas,
  normalizeQuota,
  normalizeSchoolProfile,
} from './helpers';

const SESSION_STORAGE_KEY = 'studio_rppm_smp_fase_d_session_v2';

export function saveSessionToStorage(session: StoredSession): void {
  try {
    localStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(session));
  } catch {
    // Ignore storage quota or private-mode errors
  }
}

export function loadSessionFromStorage(): StoredSession | null {
  try {
    const raw = localStorage.getItem(SESSION_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<StoredSession> | null;
    if (!parsed || typeof parsed !== 'object' || typeof parsed.session_token !== 'string') {
      return null;
    }

    if (parsed.role === 'admin') {
      return {
        role: 'admin',
        session_token: parsed.session_token,
        username: typeof parsed.username === 'string' ? parsed.username : 'Admin',
      };
    }

    if (parsed.role === 'teacher') {
      const teacherParsed = parsed as Partial<Extract<StoredSession, { role: 'teacher' }>>;
      return {
        role: 'teacher',
        session_token: parsed.session_token,
        username: typeof teacherParsed.username === 'string' ? teacherParsed.username : '',
        identitas_terkunci: normalizeIdentitas(teacherParsed.identitas_terkunci),
        app_settings: normalizeAppSettings(teacherParsed.app_settings),
        quota: normalizeQuota(teacherParsed.quota),
        school_profile: normalizeSchoolProfile(teacherParsed.school_profile),
        classrooms: Array.isArray(teacherParsed.classrooms)
          ? teacherParsed.classrooms.map((c) => normalizeClassroom(c))
          : [],
        curriculum: normalizeCurriculumList(teacherParsed.curriculum),
      };
    }

    return null;
  } catch {
    return null;
  }
}

export function clearSessionFromStorage(): void {
  try {
    localStorage.removeItem(SESSION_STORAGE_KEY);
    // Clean legacy key from earlier version if present
    localStorage.removeItem('studio_perangkat_smp_session_v1');
  } catch {
    // Ignore storage access errors
  }
}
