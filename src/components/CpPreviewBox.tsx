import { useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  BookOpen,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FlaskConical,
  ListChecks,
  RotateCcw,
  Sparkles,
} from 'lucide-react';
import { formatCpDisplayText, parseElementBadges } from '../utils/helpers';
import {
  buildSelectedCpText,
  extractRelevantCpForChapter,
} from '../utils/cpClauseFilter';

export interface CpPreviewBoxProps {
  cpText: string;
  chapterTitle?: string;
  elemen?: string;
  testId?: string;
  tone?: 'emerald' | 'slate';
  className?: string;
  onSelectedCpChange?: (effectiveCpText: string, isFocused: boolean) => void;
}

function sameIdSelection(a: readonly string[], b: readonly string[]): boolean {
  if (a.length !== b.length) return false;
  const setA = new Set(a);
  return b.every((id) => setA.has(id));
}

export function CpPreviewBox({
  cpText,
  chapterTitle = '',
  elemen,
  testId,
  tone = 'slate',
  className = '',
  onSelectedCpChange,
}: CpPreviewBoxProps) {
  const radioGroupId = useId();
  const autoResult = useMemo(
    () => extractRelevantCpForChapter(cpText, chapterTitle),
    [cpText, chapterTitle],
  );

  const [selectedContentIds, setSelectedContentIds] = useState<string[]>(
    () => autoResult.matchedContentIds,
  );
  const [selectedProcessIds, setSelectedProcessIds] = useState<string[]>(() =>
    autoResult.autoProcessId ? [autoResult.autoProcessId] : [],
  );
  const [allowMultiProcess, setAllowMultiProcess] = useState(false);
  const [showClausePicker, setShowClausePicker] = useState(false);
  const [showFullCp, setShowFullCp] = useState(false);
  const [expandFallbackSummary, setExpandFallbackSummary] = useState(false);

  const onChangeRef = useRef(onSelectedCpChange);
  onChangeRef.current = onSelectedCpChange;

  // Reset clause selections & panels whenever chapter or raw CP changes
  useEffect(() => {
    setSelectedContentIds(autoResult.matchedContentIds);
    setSelectedProcessIds(autoResult.autoProcessId ? [autoResult.autoProcessId] : []);
    setAllowMultiProcess(false);
    setShowClausePicker(false);
    setShowFullCp(false);
    setExpandFallbackSummary(false);
  }, [autoResult]);

  const allContentIds = useMemo(
    () =>
      autoResult.elements
        .filter((group) => !group.isProcessElement)
        .flatMap((group) => group.clauses.map((cl) => cl.id)),
    [autoResult.elements],
  );

  const allClauseCount = useMemo(
    () => autoResult.elements.reduce((acc, g) => acc + g.clauses.length, 0),
    [autoResult.elements],
  );

  const selectedIds = useMemo(
    () => [...selectedContentIds, ...selectedProcessIds],
    [selectedContentIds, selectedProcessIds],
  );

  const selectedContentSet = useMemo(
    () => new Set(selectedContentIds),
    [selectedContentIds],
  );
  const selectedProcessSet = useMemo(
    () => new Set(selectedProcessIds),
    [selectedProcessIds],
  );

  const isFocused = selectedIds.length > 0;
  const isManualOverride = useMemo(
    () => !sameIdSelection(selectedIds, autoResult.matchedIds),
    [selectedIds, autoResult.matchedIds],
  );

  const isProcessManualOverride = useMemo(() => {
    const autoProc = autoResult.autoProcessId ? [autoResult.autoProcessId] : [];
    return !sameIdSelection(selectedProcessIds, autoProc);
  }, [selectedProcessIds, autoResult.autoProcessId]);

  const focusedContentText = useMemo(
    () => buildSelectedCpText(autoResult.elements, selectedContentIds),
    [autoResult.elements, selectedContentIds],
  );

  const focusedProcessText = useMemo(
    () => buildSelectedCpText(autoResult.elements, selectedProcessIds),
    [autoResult.elements, selectedProcessIds],
  );

  const effectiveCpText = useMemo(() => {
    if (selectedIds.length > 0) {
      const built = buildSelectedCpText(autoResult.elements, selectedIds);
      if (built) return built;
    }
    return (cpText ?? '').trim();
  }, [autoResult.elements, selectedIds, cpText]);

  useEffect(() => {
    onChangeRef.current?.(effectiveCpText, isFocused);
  }, [effectiveCpText, isFocused]);

  const elementBadges = useMemo(() => parseElementBadges(elemen), [elemen]);
  const formattedFullCp = useMemo(() => formatCpDisplayText(cpText), [cpText]);

  const toggleContentClause = (id: string) => {
    setSelectedContentIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id],
    );
  };

  const selectSingleProcessClause = (id: string | null) => {
    setSelectedProcessIds(id ? [id] : []);
  };

  const toggleMultiProcessClause = (id: string) => {
    setSelectedProcessIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id],
    );
  };

  const handleResetAuto = () => {
    setSelectedContentIds(autoResult.matchedContentIds);
    setSelectedProcessIds(autoResult.autoProcessId ? [autoResult.autoProcessId] : []);
    setAllowMultiProcess(false);
  };

  const isEmerald = tone === 'emerald';
  const containerStyles = isEmerald
    ? 'border-emerald-200/90 bg-emerald-50'
    : 'border-slate-200/95 bg-slate-50';
  const headerTextStyles = isEmerald ? 'text-emerald-950' : 'text-indigo-950';
  const iconStyles = isEmerald ? 'text-emerald-700' : 'text-indigo-700';
  const controlBtnStyles = isEmerald
    ? 'border-emerald-200/90 bg-white text-emerald-900 hover:border-emerald-300 hover:bg-emerald-100/60'
    : 'border-slate-200/90 bg-white text-indigo-900 hover:border-indigo-300 hover:bg-indigo-50/70';
  const controlBtnActiveStyles = isEmerald
    ? 'border-emerald-600 bg-emerald-700 text-white hover:bg-emerald-800'
    : 'border-indigo-700 bg-indigo-800 text-white hover:bg-indigo-900';
  const badgeStyles = isEmerald
    ? 'border-emerald-200/80 bg-white/95 text-emerald-900'
    : 'border-indigo-200/80 bg-white/95 text-indigo-900';
  const fadeStyles = isEmerald
    ? 'from-emerald-50 via-emerald-50/90 to-transparent'
    : 'from-slate-50 via-slate-50/90 to-transparent';

  return (
    <div
      data-testid={testId}
      className={`rounded-xl border p-3.5 sm:p-4 ${containerStyles} ${className}`.trim()}
    >
      {/* Header row with title, status badge, and 2 clean control buttons */}
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2">
          <div
            className={`flex items-center gap-1.5 text-xs font-semibold ${headerTextStyles}`}
          >
            <BookOpen className={`h-3.5 w-3.5 shrink-0 ${iconStyles}`} aria-hidden="true" />
            <span>Capaian Pembelajaran (CP) Acuan · Fase D</span>
          </div>

          {formattedFullCp && (
            <span
              data-testid={testId ? `${testId}-status-badge` : undefined}
              className={
                isFocused
                  ? 'inline-flex items-center gap-1 rounded-md border border-emerald-300/90 bg-emerald-100/90 px-2 py-0.5 text-[11px] font-semibold text-emerald-900'
                  : 'inline-flex items-center gap-1 rounded-md border border-sky-200/90 bg-sky-50 px-2 py-0.5 text-[11px] font-medium text-sky-900'
              }
            >
              {isFocused ? (
                <>
                  <CheckCircle2 className="h-3 w-3 shrink-0 text-emerald-700" aria-hidden="true" />
                  <span>
                    {isManualOverride
                      ? `CP Fokus Bab (Pilihan Manual · ${selectedIds.length} klausa)`
                      : 'CP Fokus Bab (Tersaring Otomatis)'}
                  </span>
                </>
              ) : (
                <>
                  <Sparkles className="h-3 w-3 shrink-0 text-sky-700" aria-hidden="true" />
                  <span>
                    CP Acuan Fase D (Akan difokuskan otomatis oleh sistem saat generate)
                  </span>
                </>
              )}
            </span>
          )}
        </div>

        {formattedFullCp && (
          <div className="flex flex-wrap items-center gap-1.5">
            {allClauseCount > 0 && (
              <button
                type="button"
                onClick={() => setShowClausePicker((prev) => !prev)}
                aria-expanded={showClausePicker}
                data-testid={testId ? `${testId}-clause-picker-btn` : undefined}
                className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                  showClausePicker ? controlBtnActiveStyles : controlBtnStyles
                }`}
              >
                <ListChecks className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Pilih / Ganti Klausa CP</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => setShowFullCp((prev) => !prev)}
              aria-expanded={showFullCp}
              data-testid={testId ? `${testId}-full-toggle` : undefined}
              className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                showFullCp ? controlBtnActiveStyles : controlBtnStyles
              }`}
            >
              <span>{showFullCp ? 'Tutup CP Utuh' : 'Lihat CP Utuh Fase D'}</span>
              {showFullCp ? (
                <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
              ) : (
                <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
              )}
            </button>
          </div>
        )}
      </div>

      {/* Default View: Focused CP (Content + paired Keterampilan Proses) OR Compact Expandable Fase D Preview */}
      {!formattedFullCp ? (
        <p className="mt-2 text-xs italic text-slate-500">
          Teks Capaian Pembelajaran belum tersedia untuk Bab ini.
        </p>
      ) : isFocused ? (
        <div
          data-testid={testId ? `${testId}-focused-content` : undefined}
          className="mt-2.5 space-y-2"
        >
          {focusedContentText && (
            <div className="rounded-lg border border-emerald-200/80 bg-white/95 px-3.5 py-2.5">
              <p className="whitespace-pre-line text-xs leading-relaxed font-medium text-slate-800">
                {focusedContentText}
              </p>
            </div>
          )}

          {focusedProcessText && (
            <div
              data-testid={testId ? `${testId}-process-card` : undefined}
              className="rounded-lg border border-teal-200/90 bg-teal-50/85 px-3.5 py-2.5"
            >
              <div className="flex items-center gap-1.5 text-[11px] font-semibold text-teal-900">
                <FlaskConical className="h-3.5 w-3.5 shrink-0 text-teal-700" aria-hidden="true" />
                <span>
                  {isProcessManualOverride
                    ? 'Keterampilan Proses Pendukung (Pilihan Manual)'
                    : 'Keterampilan Proses Pendukung (Otomatis sesuai kata kerja & praktik)'}
                </span>
              </div>
              <p className="mt-1 whitespace-pre-line text-xs leading-relaxed text-teal-950">
                {focusedProcessText}
              </p>
            </div>
          )}
        </div>
      ) : (
        <div className="mt-2">
          {elementBadges.length > 0 && (
            <div
              data-testid={testId ? `${testId}-elements` : undefined}
              className="mb-2 flex flex-wrap gap-1.5"
            >
              {elementBadges.map((badge) => (
                <span
                  key={badge}
                  className={`inline-flex items-center rounded-md border px-2 py-0.5 text-[11px] font-medium ${badgeStyles}`}
                >
                  {badge}
                </span>
              ))}
            </div>
          )}

          <div
            data-testid={testId ? `${testId}-content` : undefined}
            className={
              expandFallbackSummary
                ? 'max-h-64 overflow-y-auto pr-1'
                : 'relative max-h-24 overflow-hidden'
            }
          >
            <p className="whitespace-pre-line text-xs leading-relaxed text-slate-700">
              {formattedFullCp}
            </p>
            {!expandFallbackSummary && (
              <div
                aria-hidden="true"
                className={`pointer-events-none absolute inset-x-0 bottom-0 h-10 bg-gradient-to-t ${fadeStyles}`}
              />
            )}
          </div>

          <button
            type="button"
            onClick={() => setExpandFallbackSummary((prev) => !prev)}
            className="mt-1.5 inline-flex items-center gap-1 text-[11px] font-semibold text-sky-800 hover:text-sky-950"
          >
            <span>
              {expandFallbackSummary ? 'Ringkas Tampilan' : 'Luaskan Ringkasan CP Fase D'}
            </span>
            {expandFallbackSummary ? (
              <ChevronUp className="h-3 w-3" aria-hidden="true" />
            ) : (
              <ChevronDown className="h-3 w-3" aria-hidden="true" />
            )}
          </button>
        </div>
      )}

      {/* Panel 1: Interactive Clause Picker (Checkboxes for Content, Radio/Optional Multi for Process) */}
      {showClausePicker && autoResult.elements.length > 0 && (
        <div
          data-testid={testId ? `${testId}-clause-picker` : undefined}
          className="mt-3 rounded-xl border border-slate-200/95 bg-white p-3.5 shadow-2xs"
        >
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 pb-2.5">
            <div className="text-xs text-slate-700">
              <span className="font-semibold text-slate-900">
                Pilih / Ganti Klausa CP untuk Bab ini
              </span>{' '}
              <span className="text-slate-500">
                ({selectedIds.length} dari {allClauseCount} klausa dipilih)
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              {autoResult.hasDirectMatch && isManualOverride && (
                <button
                  type="button"
                  onClick={handleResetAuto}
                  className="inline-flex items-center gap-1 rounded-md border border-emerald-200 bg-emerald-50 px-2 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-100"
                >
                  <RotateCcw className="h-3 w-3" aria-hidden="true" />
                  <span>Reset Otomatis</span>
                </button>
              )}
              {allContentIds.length > 0 && (
                <button
                  type="button"
                  onClick={() => setSelectedContentIds(allContentIds)}
                  className="rounded-md border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                >
                  Pilih Semua Konten
                </button>
              )}
              <button
                type="button"
                onClick={() => {
                  setSelectedContentIds([]);
                  setSelectedProcessIds([]);
                }}
                className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50"
              >
                Pakai CP Utuh
              </button>
            </div>
          </div>

          <div className="mt-3 max-h-72 space-y-3.5 overflow-y-auto pr-1">
            {autoResult.elements.map((group) => {
              if (group.isProcessElement) {
                return (
                  <div
                    key={group.elementName}
                    className="space-y-1.5 rounded-lg border border-teal-200/80 bg-teal-50/40 p-2.5"
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex flex-wrap items-center gap-2">
                        <p className="text-[11px] font-bold uppercase tracking-wide text-teal-900">
                          {group.elementName}
                        </p>
                        <span className="rounded border border-teal-200 bg-white px-1.5 py-0.5 text-[10px] font-medium text-teal-800">
                          {allowMultiProcess
                            ? 'Multi-Pilih Aktif'
                            : 'Pilihan Tunggal · Pendukung Praktik'}
                        </span>
                      </div>

                      <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] font-medium text-teal-900">
                        <input
                          type="checkbox"
                          checked={allowMultiProcess}
                          onChange={(e) => {
                            const nextMulti = e.target.checked;
                            setAllowMultiProcess(nextMulti);
                            if (!nextMulti && selectedProcessIds.length > 1) {
                              setSelectedProcessIds([selectedProcessIds[0]]);
                            }
                          }}
                          className="h-3 w-3 rounded border-teal-300 text-teal-700 focus:ring-teal-600"
                        />
                        <span>Izinkan pilih &gt;1</span>
                      </label>
                    </div>

                    <div className="space-y-1.5">
                      {!allowMultiProcess && (
                        <label
                          className={`flex cursor-pointer items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs transition-colors ${
                            selectedProcessIds.length === 0
                              ? 'border-slate-400 bg-white font-medium text-slate-900'
                              : 'border-slate-200/80 bg-white/70 text-slate-600 hover:bg-white'
                          }`}
                        >
                          <input
                            type="radio"
                            name={`${radioGroupId}-process`}
                            checked={selectedProcessIds.length === 0}
                            onChange={() => selectSingleProcessClause(null)}
                            className="h-3.5 w-3.5 shrink-0 border-slate-300 text-teal-700 focus:ring-teal-600"
                          />
                          <span>Tanpa Keterampilan Proses (hanya klausa pemahaman)</span>
                        </label>
                      )}

                      {group.clauses.map((clause) => {
                        const checked = selectedProcessSet.has(clause.id);
                        const isAutoPick = clause.id === autoResult.autoProcessId;
                        return (
                          <label
                            key={clause.id}
                            className={`flex cursor-pointer items-start gap-2 rounded-lg border px-2.5 py-2 text-xs leading-relaxed transition-colors ${
                              checked
                                ? 'border-teal-400/90 bg-white text-slate-900 shadow-2xs'
                                : 'border-teal-100 bg-white/70 text-slate-700 hover:bg-white'
                            }`}
                          >
                            <input
                              type={allowMultiProcess ? 'checkbox' : 'radio'}
                              name={
                                allowMultiProcess
                                  ? undefined
                                  : `${radioGroupId}-process`
                              }
                              checked={checked}
                              onChange={() =>
                                allowMultiProcess
                                  ? toggleMultiProcessClause(clause.id)
                                  : selectSingleProcessClause(clause.id)
                              }
                              className="mt-0.5 h-3.5 w-3.5 shrink-0 border-teal-300 text-teal-700 focus:ring-teal-600"
                            />
                            <span className="flex-1">
                              {clause.text}
                              {isAutoPick && (
                                <span className="ml-1.5 inline-block rounded bg-teal-100 px-1.5 py-0.5 text-[10px] font-semibold text-teal-800">
                                  Rekomendasi Otomatis
                                </span>
                              )}
                            </span>
                          </label>
                        );
                      })}
                    </div>
                  </div>
                );
              }

              return (
                <div key={group.elementName} className="space-y-1.5">
                  <p className="text-[11px] font-bold uppercase tracking-wide text-indigo-900">
                    {group.elementName}
                  </p>

                  <div className="space-y-1.5">
                    {group.clauses.map((clause) => {
                      const checked = selectedContentSet.has(clause.id);
                      return (
                        <label
                          key={clause.id}
                          className={`flex cursor-pointer items-start gap-2 rounded-lg border px-2.5 py-2 text-xs leading-relaxed transition-colors ${
                            checked
                              ? 'border-emerald-300/90 bg-emerald-50/70 text-slate-900'
                              : 'border-slate-200/80 bg-slate-50/50 text-slate-700 hover:bg-slate-50'
                          }`}
                        >
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleContentClause(clause.id)}
                            className="mt-0.5 h-3.5 w-3.5 shrink-0 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
                          />
                          <span>{clause.text}</span>
                        </label>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Panel 2: Full Official Fase D CP (Read-Only) */}
      {showFullCp && formattedFullCp && (
        <div
          data-testid={testId ? `${testId}-full-drawer` : undefined}
          className="mt-3 rounded-xl border border-slate-200/95 bg-white/95 p-3.5"
        >
          <p className="text-[11px] font-bold uppercase tracking-wide text-slate-600">
            Teks Utuh CP Resmi Fase D (Referensi Read-Only)
          </p>
          {elementBadges.length > 0 && (
            <div className="mt-2 flex flex-wrap gap-1.5">
              {elementBadges.map((badge) => (
                <span
                  key={badge}
                  className={`inline-flex items-center rounded-md border px-2 py-0.5 text-[11px] font-medium ${badgeStyles}`}
                >
                  {badge}
                </span>
              ))}
            </div>
          )}
          <div className="mt-2.5 max-h-64 overflow-y-auto pr-1.5">
            <p className="whitespace-pre-line text-xs leading-relaxed text-slate-700">
              {formattedFullCp}
            </p>
          </div>
        </div>
      )}
    </div>
  );
}
