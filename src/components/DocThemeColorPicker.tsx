import { useCallback, useEffect, useState } from 'react';
import { Check, Palette } from 'lucide-react';
import {
  DOC_THEME_CHANGE_EVENT,
  DOC_THEME_OPTIONS,
  DOC_THEME_PALETTES,
  DOC_THEME_STORAGE_KEY,
  getSavedDocThemeColor,
  isValidDocThemeColor,
  saveDocThemeColor,
  type DocThemeColor,
  type DocThemePalette,
} from '../utils/docxStyleConfig';

export function useDocThemeColor(): {
  themeColor: DocThemeColor;
  palette: DocThemePalette;
  setThemeColor: (color: DocThemeColor) => void;
} {
  const [themeColor, setThemeColorState] = useState<DocThemeColor>(() =>
    getSavedDocThemeColor(),
  );

  useEffect(() => {
    const handleCustomEvent = (evt: Event) => {
      const detail = (evt as CustomEvent<DocThemeColor>).detail;
      if (isValidDocThemeColor(detail)) {
        setThemeColorState(detail);
      }
    };

    const handleStorageEvent = (evt: StorageEvent) => {
      if (evt.key === DOC_THEME_STORAGE_KEY && isValidDocThemeColor(evt.newValue)) {
        setThemeColorState(evt.newValue);
      }
    };

    window.addEventListener(DOC_THEME_CHANGE_EVENT, handleCustomEvent);
    window.addEventListener('storage', handleStorageEvent);
    return () => {
      window.removeEventListener(DOC_THEME_CHANGE_EVENT, handleCustomEvent);
      window.removeEventListener('storage', handleStorageEvent);
    };
  }, []);

  const setThemeColor = useCallback((color: DocThemeColor) => {
    saveDocThemeColor(color);
    setThemeColorState(color);
  }, []);

  return {
    themeColor,
    palette: DOC_THEME_PALETTES[themeColor],
    setThemeColor,
  };
}

interface DocThemeColorPickerProps {
  value: DocThemeColor;
  onChange: (color: DocThemeColor) => void;
  className?: string;
}

export function DocThemeColorPicker({
  value,
  onChange,
  className = '',
}: DocThemeColorPickerProps) {
  return (
    <div
      data-testid="doc-theme-picker"
      role="group"
      aria-label="Pilih warna tema dokumen"
      className={`no-print flex flex-wrap items-center gap-2 rounded-xl border border-slate-200/90 bg-white/90 px-3 py-2 ${className}`}
    >
      <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700">
        <Palette className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
        <span>Warna Dokumen:</span>
      </span>

      <div className="flex flex-wrap items-center gap-1.5">
        {DOC_THEME_OPTIONS.map((opt) => {
          const active = value === opt.id;
          return (
            <button
              key={opt.id}
              type="button"
              data-testid={`doc-theme-btn-${opt.id}`}
              aria-pressed={active}
              onClick={() => onChange(opt.id)}
              style={
                active
                  ? {
                      borderColor: opt.primaryHex,
                      backgroundColor: opt.tintHex,
                      color: opt.primaryHex,
                    }
                  : undefined
              }
              className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-semibold transition-all whitespace-nowrap ${
                active
                  ? 'shadow-xs ring-1 ring-offset-1'
                  : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50'
              }`}
            >
              <span
                className="inline-flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded-full"
                style={{ backgroundColor: opt.primaryHex }}
                aria-hidden="true"
              >
                {active && <Check className="h-2.5 w-2.5 text-white stroke-[3]" />}
              </span>
              <span>{opt.label}</span>
            </button>
          );
        })}
      </div>
    </div>
  );
}
