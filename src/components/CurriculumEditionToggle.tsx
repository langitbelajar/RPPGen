import React from 'react';
import { BookMarked, Loader2 } from 'lucide-react';
import { CurriculumEdition } from '../types';

interface CurriculumEditionToggleProps {
  value: CurriculumEdition;
  onChange: (edition: CurriculumEdition) => void;
  isLoading?: boolean;
  disabled?: boolean;
  label?: string;
  helperText?: string;
  testId?: string;
}

export const CurriculumEditionToggle: React.FC<CurriculumEditionToggleProps> = ({
  value,
  onChange,
  isLoading = false,
  disabled = false,
  label = 'Edisi Kurikulum & Urutan Bab',
  helperText,
  testId = 'curriculum-edition-toggle',
}) => {
  const isDisabled = disabled || isLoading;

  return (
    <div
      data-testid={testId}
      className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5 rounded-2xl border border-indigo-200/80 bg-indigo-50/60 px-4 py-3"
    >
      <div className="min-w-0">
        <div className="flex items-center gap-2 text-xs font-bold uppercase tracking-wide text-indigo-900">
          <BookMarked className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
          <span>{label}</span>
          {isLoading && (
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold normal-case text-indigo-600">
              <Loader2 className="w-3 h-3 animate-spin" />
              Memuat daftar Bab...
            </span>
          )}
        </div>
        {helperText && (
          <p className="text-[11px] text-slate-600 mt-0.5 leading-snug">{helperText}</p>
        )}
      </div>

      <div
        role="group"
        aria-label={label}
        className="inline-flex items-center p-1 rounded-xl bg-white border border-indigo-200 shadow-xs shrink-0 self-start sm:self-auto"
      >
        <button
          type="button"
          data-testid={`${testId}-cp-baru`}
          disabled={isDisabled}
          aria-pressed={value === 'cp_baru'}
          onClick={() => {
            if (value !== 'cp_baru') onChange('cp_baru');
          }}
          className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer disabled:cursor-not-allowed ${
            value === 'cp_baru'
              ? 'bg-indigo-600 text-white shadow-xs'
              : 'text-slate-600 hover:text-indigo-700 hover:bg-indigo-50/70'
          }`}
        >
          CP Baru (2023–2026)
        </button>
        <button
          type="button"
          data-testid={`${testId}-cp-lama`}
          disabled={isDisabled}
          aria-pressed={value === 'cp_lama'}
          onClick={() => {
            if (value !== 'cp_lama') onChange('cp_lama');
          }}
          className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer disabled:cursor-not-allowed ${
            value === 'cp_lama'
              ? 'bg-amber-600 text-white shadow-xs'
              : 'text-slate-600 hover:text-amber-800 hover:bg-amber-50/70'
          }`}
        >
          CP Lama (2021)
        </button>
      </div>
    </div>
  );
};
