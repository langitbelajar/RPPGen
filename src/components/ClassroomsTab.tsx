import { useState } from 'react';
import { Pencil, Plus, Trash2, Users } from 'lucide-react';
import type { Classroom, ClassroomPayload } from '../types';
import { getDominantVibeLabel } from '../utils/helpers';
import { ClassroomModal } from './ClassroomModal';
import { ConfirmDialog } from './ConfirmDialog';

interface ClassroomsTabProps {
  classrooms: Classroom[];
  onSaveClassroom: (payload: ClassroomPayload) => Promise<void>;
  onDeleteClassroom: (classroomId: string) => Promise<void>;
}

export function ClassroomsTab({
  classrooms,
  onSaveClassroom,
  onDeleteClassroom,
}: ClassroomsTabProps) {
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingClassroom, setEditingClassroom] = useState<Classroom | null>(null);
  const [deletingClassroom, setDeletingClassroom] = useState<Classroom | null>(null);
  const [isDeleting, setIsDeleting] = useState(false);

  function handleOpenCreate() {
    setEditingClassroom(null);
    setIsModalOpen(true);
  }

  function handleOpenEdit(classroom: Classroom) {
    setEditingClassroom(classroom);
    setIsModalOpen(true);
  }

  async function handleConfirmDelete() {
    if (!deletingClassroom) return;
    setIsDeleting(true);
    try {
      await onDeleteClassroom(deletingClassroom.id);
      setDeletingClassroom(null);
    } finally {
      setIsDeleting(false);
    }
  }

  return (
    <div className="animate-fade-in space-y-6">
      <div className="flex flex-col gap-4 border-b border-slate-200 pb-5 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Profil Rombel / Karakter Murid
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Kelola profil setiap rombongan belajar agar skenario RPPM, diferensiasi, dan LKM otomatis menyesuaikan dinamika murid di kelas.
          </p>
        </div>

        <button
          type="button"
          onClick={handleOpenCreate}
          className="inline-flex shrink-0 items-center justify-center gap-2 rounded-xl bg-indigo-900 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition-colors hover:bg-indigo-800 whitespace-nowrap"
        >
          <Plus className="h-4 w-4" aria-hidden="true" />
          <span>Tambah Rombel Baru</span>
        </button>
      </div>

      {classrooms.length === 0 ? (
        <div className="glass-panel rounded-2xl border-dashed px-6 py-14 text-center">
          <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-indigo-50 text-indigo-800">
            <Users className="h-6 w-6" aria-hidden="true" />
          </div>
          <h2 className="text-base font-semibold text-slate-900">
            Belum Ada Rombel Tersimpan
          </h2>
          <p className="mx-auto mt-1.5 max-w-md text-sm leading-relaxed text-slate-600">
            Tambahkan minimal satu profil rombel (misalnya Kelas VII-A atau VIII-B) beserta komposisi kesiapan murid agar Anda dapat mulai menyusun RPPM.
          </p>
          <button
            type="button"
            onClick={handleOpenCreate}
            className="mt-5 inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-indigo-800 whitespace-nowrap"
          >
            <Plus className="h-4 w-4" aria-hidden="true" />
            <span>Tambah Rombel Pertama</span>
          </button>
        </div>
      ) : (
        <div
          data-testid="classrooms-grid"
          className="grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-3"
        >
          {classrooms.map((cls) => {
            const pct = cls.student_profile.readiness_distribution_pct;
            const vibeLabel = getDominantVibeLabel(
              cls.student_profile.interaction_dynamics.dominant_vibe,
            );

            return (
              <article
                key={cls.id}
                className="glass-panel flex flex-col justify-between rounded-2xl p-5 transition-colors hover:border-indigo-300"
              >
                <div>
                  <div className="flex items-start justify-between gap-2">
                    <div>
                      <h2 className="text-lg font-bold text-slate-900">{cls.name}</h2>
                      <p className="mt-0.5 text-xs tabular-nums text-slate-500">
                        Kelas {cls.grade_level}
                        <span className="mx-1.5 text-slate-300" aria-hidden="true">
                          ·
                        </span>
                        {cls.student_count} murid
                      </p>
                    </div>

                    <div className="flex shrink-0 items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => handleOpenEdit(cls)}
                        aria-label={`Edit rombel ${cls.name}`}
                        className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-indigo-300 hover:bg-indigo-50 hover:text-indigo-900 whitespace-nowrap"
                      >
                        <Pencil className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>Edit</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => setDeletingClassroom(cls)}
                        aria-label={`Hapus rombel ${cls.name}`}
                        className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-1.5 text-red-600 transition-colors hover:border-red-200 hover:bg-red-50"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </div>

                  <div className="mt-4 space-y-3 border-t border-slate-100 pt-4">
                    <div>
                      <p className="text-xs text-slate-500">Dinamika Kelas</p>
                      <p className="mt-0.5 text-sm font-medium text-slate-800">{vibeLabel}</p>
                    </div>

                    <div>
                      <p className="mb-1.5 text-xs text-slate-500">
                        Kesiapan Belajar Murid
                      </p>
                      <div className="flex h-2 w-full overflow-hidden rounded-full bg-slate-100">
                        <div
                          className="bg-amber-500"
                          style={{ width: `${pct.needs_scaffolding}%` }}
                        />
                        <div
                          className="bg-indigo-700"
                          style={{ width: `${pct.on_track}%` }}
                        />
                        <div
                          className="bg-emerald-600"
                          style={{ width: `${pct.ready_for_challenge}%` }}
                        />
                      </div>
                      <div className="mt-2 grid grid-cols-3 gap-1 text-[11px] tabular-nums text-slate-600">
                        <div>
                          <span className="font-semibold text-amber-700">
                            {pct.needs_scaffolding}%
                          </span>{' '}
                          bimbingan
                        </div>
                        <div className="text-center">
                          <span className="font-semibold text-indigo-800">{pct.on_track}%</span>{' '}
                          reguler
                        </div>
                        <div className="text-right">
                          <span className="font-semibold text-emerald-700">
                            {pct.ready_for_challenge}%
                          </span>{' '}
                          HOTS
                        </div>
                      </div>
                    </div>
                  </div>
                </div>

                <div className="mt-4 border-t border-slate-100 pt-3 text-xs text-slate-500">
                  {cls.student_profile.special_needs.has_special_needs ? (
                    <span className="font-medium text-indigo-800">
                      Akomodasi inklusi aktif (
                      {cls.student_profile.special_needs.accommodations.length} catatan)
                    </span>
                  ) : (
                    <span>Tanpa catatan akomodasi inklusi</span>
                  )}
                </div>
              </article>
            );
          })}
        </div>
      )}

      {isModalOpen && (
        <ClassroomModal
          initialClassroom={editingClassroom}
          onClose={() => setIsModalOpen(false)}
          onSave={onSaveClassroom}
        />
      )}

      {deletingClassroom && (
        <ConfirmDialog
          title={`Hapus Rombel ${deletingClassroom.name}?`}
          description={`Profil rombel ${deletingClassroom.name} (Kelas ${deletingClassroom.grade_level}) akan dihapus dari daftar kelas Anda.`}
          confirmLabel="Ya, Hapus Rombel"
          variant="danger"
          isLoading={isDeleting}
          onCancel={() => setDeletingClassroom(null)}
          onConfirm={() => void handleConfirmDelete()}
        />
      )}
    </div>
  );
}
