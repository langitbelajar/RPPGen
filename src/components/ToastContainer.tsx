import { AlertCircle, CheckCircle2, Info, X } from 'lucide-react';
import type { ToastMessage } from '../types';

interface ToastContainerProps {
  toasts: ToastMessage[];
  onDismiss: (id: number) => void;
}

export function ToastContainer({ toasts, onDismiss }: ToastContainerProps) {
  if (toasts.length === 0) return null;

  return (
    <div
      aria-live="polite"
      className="no-print fixed bottom-4 left-4 right-4 z-50 flex flex-col gap-2.5 sm:left-auto sm:right-5 sm:bottom-5 sm:w-full sm:max-w-sm"
    >
      {toasts.map((toast) => {
        const tone =
          toast.type === 'success'
            ? 'border-emerald-200 bg-emerald-50 text-emerald-950'
            : toast.type === 'error'
              ? 'border-red-200 bg-red-50 text-red-950'
              : 'border-indigo-200 bg-indigo-50 text-indigo-950';

        const Icon =
          toast.type === 'success'
            ? CheckCircle2
            : toast.type === 'error'
              ? AlertCircle
              : Info;

        const iconColor =
          toast.type === 'success'
            ? 'text-emerald-600'
            : toast.type === 'error'
              ? 'text-red-600'
              : 'text-indigo-700';

        return (
          <div
            key={toast.id}
            role={toast.type === 'error' ? 'alert' : 'status'}
            className={`animate-fade-in flex items-start gap-2.5 rounded-xl border px-4 py-3 text-sm shadow-lg ${tone}`}
          >
            <Icon className={`mt-0.5 h-4 w-4 shrink-0 ${iconColor}`} aria-hidden="true" />
            <p className="min-w-0 flex-1 break-words leading-relaxed">{toast.text}</p>
            <button
              type="button"
              onClick={() => onDismiss(toast.id)}
              aria-label="Tutup notifikasi"
              className="rounded-md p-0.5 text-slate-500 transition-colors hover:bg-black/5 hover:text-slate-800"
            >
              <X className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
        );
      })}
    </div>
  );
}
