import { useMemo, useState, type RefObject } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  FileDown,
  FileSpreadsheet,
  FileText,
  Link2,
  ListChecks,
  Loader2,
  Printer,
  Table2,
} from 'lucide-react';
import type {
  GenerateAnnualPlanResponse,
  PromesRowItem,
  ProtaRowItem,
} from '../types';
import {
  GANJIL_MONTHS,
  GENAP_MONTHS,
  cleanItem,
  computeAnnualTotals,
  formatNipDisplay,
  getPromesRowJp,
  getWeeksArray,
  safeNumber,
  stripLatexDollar,
  toStringList,
} from '../utils/helpers';
import {
  downloadAnnualExcel,
  downloadAnnualWord,
} from '../utils/AnnualExportBuilder';
import { DocThemeColorPicker, useDocThemeColor } from './DocThemeColorPicker';

interface AnnualPlanPreviewProps {
  annualResult: GenerateAnnualPlanResponse;
  autoWordFilename: string | null;
  syncedNotice?: string | null;
  fallbackJpPerWeek?: number;
  fallbackWeeksGanjil?: number;
  fallbackWeeksGenap?: number;
  previewRef?: RefObject<HTMLDivElement | null>;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

function safeClean(value: unknown, fallback = '-'): string {
  const cleaned = stripLatexDollar(value, '');
  return cleaned.length > 0 ? cleaned : fallback;
}

function resolveSemesterMonths(
  raw: string[] | undefined,
  fallback: readonly string[],
): string[] {
  if (Array.isArray(raw) && raw.length === 6) {
    return raw.map((m, idx) => stripLatexDollar(m, fallback[idx] ?? `Bulan ${idx + 1}`));
  }
  return [...fallback];
}

function splitProtaRows(rows: ProtaRowItem[]): {
  ganjil: ProtaRowItem[];
  genap: ProtaRowItem[];
} {
  const ganjil: ProtaRowItem[] = [];
  const genap: ProtaRowItem[] = [];
  for (const row of rows) {
    const sem = stripLatexDollar(row?.semester, '').toLowerCase();
    if (sem.includes('genap')) {
      genap.push(row);
    } else {
      ganjil.push(row);
    }
  }
  return { ganjil, genap };
}

export function AnnualPlanPreview({
  annualResult,
  autoWordFilename,
  syncedNotice = null,
  fallbackJpPerWeek = 4,
  fallbackWeeksGanjil = 18,
  fallbackWeeksGenap = 16,
  previewRef,
  onNotify,
}: AnnualPlanPreviewProps) {
  const [previewTab, setPreviewTab] = useState<'atp' | 'prota' | 'promes'>('atp');
  const [downloadingExcel, setDownloadingExcel] = useState(false);
  const [downloadingWord, setDownloadingWord] = useState(false);
  const { themeColor, palette, setThemeColor } = useDocThemeColor();

  const annualTotals = useMemo(
    () => computeAnnualTotals(annualResult.dokumen),
    [annualResult],
  );

  const auditWarnings = useMemo(
    () => toStringList(annualResult.audit_warnings),
    [annualResult],
  );

  const resId = annualResult.identitas_terkunci;
  const isAnonymous = Boolean(resId?.is_anonymous);
  const resMeta = annualResult.metadata_tahunan;
  const resDok = annualResult.dokumen;
  const teacherNip = formatNipDisplay(resId?.nip_type, resId?.nip);
  const principalNip = formatNipDisplay(resId?.principal_nip_type, resId?.principal_nip);

  const atpRows = Array.isArray(resDok?.pemetaan_atp) ? resDok.pemetaan_atp : [];
  const protaRows = Array.isArray(resDok?.prota) ? resDok.prota : [];
  const { ganjil: protaGanjil, genap: protaGenap } = splitProtaRows(protaRows);

  const ganjilMonths = resolveSemesterMonths(resDok?.promes_ganjil?.bulan, GANJIL_MONTHS);
  const genapMonths = resolveSemesterMonths(resDok?.promes_genap?.bulan, GENAP_MONTHS);
  const promesGanjilRows: PromesRowItem[] = Array.isArray(resDok?.promes_ganjil?.baris)
    ? resDok.promes_ganjil.baris
    : [];
  const promesGenapRows: PromesRowItem[] = Array.isArray(resDok?.promes_genap?.baris)
    ? resDok.promes_genap.baris
    : [];

  const jpPerWeekDisplay = safeNumber(resMeta?.jp_per_minggu, fallbackJpPerWeek);
  const weeksGanjilDisplay = safeNumber(resMeta?.pekan_efektif_ganjil, fallbackWeeksGanjil);
  const weeksGenapDisplay = safeNumber(resMeta?.pekan_efektif_genap, fallbackWeeksGenap);

  function handleDownloadExcel() {
    setDownloadingExcel(true);
    try {
      const filename = downloadAnnualExcel(annualResult);
      onNotify('success', `Berhasil mengunduh Excel Editable: ${filename}`);
    } catch {
      onNotify('error', 'Gagal membuat file Excel Editable (.xlsx).');
    } finally {
      setDownloadingExcel(false);
    }
  }

  async function handleDownloadWord() {
    setDownloadingWord(true);
    try {
      const filename = await downloadAnnualWord(annualResult, themeColor);
      onNotify('success', `Berhasil mengunduh Word Resmi: ${filename}`);
    } catch {
      onNotify('error', 'Gagal membuat file Word Resmi (.docx).');
    } finally {
      setDownloadingWord(false);
    }
  }

  function renderSignatureBlock(testId: string) {
    if (isAnonymous) return null;
    return (
      <div
        data-testid={testId}
        className="print-avoid-break grid grid-cols-1 gap-8 pt-6 text-sm text-slate-800 sm:grid-cols-2"
      >
        <div>
          <p>Mengetahui,</p>
          <p>Kepala Sekolah,</p>
          <div className="h-16" aria-hidden="true" />
          <p className="font-bold text-slate-900 underline underline-offset-4">
            {safeClean(resId?.principal_name)}
          </p>
          <p className="mt-0.5 text-xs tabular-nums text-slate-600">{principalNip}</p>
        </div>
        <div>
          <p>{safeClean(resMeta?.tanggal_dibuat)}</p>
          <p>Guru Mata Pelajaran,</p>
          <div className="h-16" aria-hidden="true" />
          <p className="font-bold text-slate-900 underline underline-offset-4">
            {safeClean(resId?.full_name)}
          </p>
          <p className="mt-0.5 text-xs tabular-nums text-slate-600">{teacherNip}</p>
        </div>
      </div>
    );
  }

  function renderPromesMatrix(
    semester: 'Ganjil' | 'Genap',
    months: string[],
    rows: PromesRowItem[],
    totalJp: number,
    weekTotals: number[],
    pekanEfektif: number,
  ) {
    return (
      <div
        data-testid={`promes-matrix-${semester.toLowerCase()}`}
        className={`space-y-4 ${semester === 'Genap' ? 'print-page-break pt-6 border-t border-slate-200' : ''}`}
      >
        <div
          className="flex flex-col gap-1 border-b-2 pb-3 sm:flex-row sm:items-end sm:justify-between"
          style={{ borderBottomColor: palette.primaryHex }}
        >
          <div>
            <h3
              className="print-doc-title text-base font-bold tracking-tight sm:text-lg"
              style={{ color: palette.primaryHex }}
            >
              PROGRAM SEMESTER {semester.toUpperCase()} (PROMES)
            </h3>
            <p className="text-xs font-medium text-slate-600">
              {safeClean(resId?.subject_area)} · {safeClean(resMeta?.kelas)} · Tahun Ajaran{' '}
              {safeClean(resMeta?.tahun_ajaran)}
            </p>
          </div>
          <p className="text-xs font-semibold tabular-nums text-slate-700">
            Pekan Efektif: {pekanEfektif} pekan × {jpPerWeekDisplay} JP ={' '}
            {pekanEfektif * jpPerWeekDisplay} JP
          </p>
        </div>

        <div
          className="overflow-x-auto rounded-xl border"
          style={{ borderColor: palette.borderHex }}
        >
          <table className="w-full min-w-[980px] border-collapse bg-white text-xs">
            <thead>
              <tr
                style={{
                  backgroundColor: palette.primaryHex,
                  color: '#FFFFFF',
                }}
              >
                <th
                  rowSpan={2}
                  className="w-10 border px-2 py-2 text-center font-semibold"
                  style={{ borderColor: palette.borderHex }}
                >
                  No
                </th>
                <th
                  rowSpan={2}
                  className="min-w-[200px] border px-3 py-2 text-left font-semibold"
                  style={{ borderColor: palette.borderHex }}
                >
                  Bab / Kegiatan Pembelajaran
                </th>
                <th
                  rowSpan={2}
                  className="w-20 border px-2 py-2 text-center font-semibold"
                  style={{ borderColor: palette.borderHex }}
                >
                  Kode TP
                </th>
                <th
                  rowSpan={2}
                  className="w-12 border px-2 py-2 text-center font-semibold"
                  style={{ borderColor: palette.borderHex }}
                >
                  JP
                </th>
                {months.map((month) => (
                  <th
                    key={month}
                    colSpan={4}
                    className="border px-1.5 py-1.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {month}
                  </th>
                ))}
              </tr>
              <tr
                style={{
                  backgroundColor: palette.tintHex,
                  color: palette.primaryHex,
                }}
              >
                {months.map((month) =>
                  [1, 2, 3, 4].map((weekNum) => (
                    <th
                      key={`${month}-w${weekNum}`}
                      className="w-7 border px-1 py-1 text-center text-[11px] font-bold tabular-nums"
                      style={{ borderColor: palette.borderHex }}
                    >
                      {weekNum}
                    </th>
                  )),
                )}
              </tr>
            </thead>
            <tbody>
              {rows.length === 0 ? (
                <tr>
                  <td
                    colSpan={28}
                    className="border border-slate-200 px-4 py-6 text-center text-slate-500"
                  >
                    Belum ada baris jadwal untuk Promes Semester {semester}.
                  </td>
                </tr>
              ) : (
                rows.map((row, idx) => {
                  const rowJp = getPromesRowJp(row, months);
                  return (
                    <tr key={`${semester}-row-${idx}`} className="hover:bg-slate-50/70">
                      <td className="border border-slate-200 px-2 py-2 text-center tabular-nums text-slate-600">
                        {idx + 1}
                      </td>
                      <td className="border border-slate-200 px-3 py-2 font-medium text-slate-900">
                        {safeClean(row?.bab_atau_kegiatan)}
                      </td>
                      <td
                        className="border border-slate-200 px-2 py-2 text-center font-semibold tabular-nums"
                        style={{ color: palette.primaryHex }}
                      >
                        {safeClean(row?.kode_tp)}
                      </td>
                      <td className="border border-slate-200 px-2 py-2 text-center font-bold tabular-nums text-slate-900">
                        {rowJp}
                      </td>
                      {months.flatMap((month) => {
                        const weeks = getWeeksArray(row?.distribusi_bulan, month);
                        return weeks.map((val, wIdx) => (
                          <td
                            key={`${month}-${wIdx}`}
                            className={`border border-slate-200 px-1 py-2 text-center tabular-nums ${
                              val > 0 ? 'font-semibold' : 'text-slate-300'
                            }`}
                            style={
                              val > 0
                                ? {
                                    backgroundColor: palette.tintHex,
                                    color: palette.primaryHex,
                                  }
                                : undefined
                            }
                          >
                            {val > 0 ? val : '–'}
                          </td>
                        ));
                      })}
                    </tr>
                  );
                })
              )}
            </tbody>
            <tfoot>
              <tr
                className="font-bold"
                style={{
                  backgroundColor: palette.tintHex,
                  color: palette.primaryHex,
                }}
              >
                <td
                  colSpan={3}
                  className="border px-3 py-2.5 text-right uppercase tracking-wide"
                  style={{ borderColor: palette.borderHex }}
                >
                  Total JP Semester {semester}
                </td>
                <td
                  data-testid={`promes-total-${semester.toLowerCase()}`}
                  className="border px-2 py-2.5 text-center tabular-nums"
                  style={{ borderColor: palette.borderHex }}
                >
                  {totalJp}
                </td>
                {weekTotals.map((val, idx) => (
                  <td
                    key={`${semester}-wt-${idx}`}
                    className="border px-1 py-2.5 text-center tabular-nums"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {val > 0 ? val : ''}
                  </td>
                ))}
              </tr>
            </tfoot>
          </table>
        </div>

        {renderSignatureBlock(`promes-signature-${semester.toLowerCase()}`)}
      </div>
    );
  }

  return (
    <section
      ref={previewRef}
      aria-label="Pratinjau Paket CP-TP-ATP, Prota, dan Promes"
      data-testid="annual-preview-section"
      className="mt-8 scroll-mt-4 space-y-5"
    >
      {/* Stateless Reminder & 3 Main Export Buttons */}
      <div className="no-print rounded-2xl border border-emerald-200/90 bg-emerald-50/90 p-5 backdrop-blur-md">
        <div className="flex flex-col gap-4">
          <div className="flex items-start gap-3">
            <CheckCircle2
              className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600"
              aria-hidden="true"
            />
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-emerald-950 sm:text-base">
                Paket CP–TP–ATP, Prota &amp; Promes ({safeClean(resMeta?.kelas)}) berhasil disusun!
              </h2>
              <p className="mt-1 text-xs leading-relaxed text-emerald-900">
                {isAnonymous
                  ? 'Dokumen bersifat stateless dan dicetak bersih tanpa identitas sekolah, guru, maupun kepala sekolah. Unduh versi Excel Editable (.xlsx) untuk menyunting angka JP, atau Word Resmi (.docx) A4 Landscape.'
                  : 'Dokumen bersifat stateless dan tidak disimpan di server. Unduh versi Excel Editable (.xlsx) jika Anda ingin mengubah angka JP atau matriks minggu, atau simpan Word Resmi (.docx) A4 Landscape.'}
              </p>
              {autoWordFilename && (
                <p className="mt-1.5 break-all text-xs text-emerald-800">
                  Word resmi otomatis terunduh:{' '}
                  <strong className="font-semibold">{autoWordFilename}</strong>
                </p>
              )}
              {syncedNotice && (
                <p
                  data-testid="annual-sync-notice"
                  className="mt-2 inline-flex items-center gap-1.5 rounded-lg border border-indigo-200/80 bg-indigo-50/90 px-3 py-1.5 text-xs font-semibold text-indigo-900"
                >
                  <Link2 className="h-3.5 w-3.5 shrink-0 text-indigo-700" aria-hidden="true" />
                  <span>{syncedNotice}</span>
                </p>
              )}
            </div>
          </div>

          <DocThemeColorPicker value={themeColor} onChange={setThemeColor} />

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={handleDownloadExcel}
              disabled={downloadingExcel}
              className="inline-flex items-center gap-2 rounded-xl bg-emerald-700 px-5 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-emerald-600 disabled:opacity-60 whitespace-nowrap sm:text-sm"
            >
              {downloadingExcel ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <FileSpreadsheet className="h-4 w-4" aria-hidden="true" />
              )}
              <span>Unduh Excel Editable (.xlsx)</span>
            </button>

            <button
              type="button"
              onClick={() => void handleDownloadWord()}
              disabled={downloadingWord}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-5 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap sm:text-sm"
            >
              {downloadingWord ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <FileDown className="h-4 w-4" aria-hidden="true" />
              )}
              <span>Unduh Word Resmi (.docx)</span>
            </button>

            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-2 rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 whitespace-nowrap sm:text-sm"
            >
              <Printer className="h-4 w-4" aria-hidden="true" />
              <span>Cetak / Simpan PDF</span>
            </button>
          </div>
        </div>
      </div>

      {/* Optional Audit Warnings */}
      {auditWarnings.length > 0 && (
        <div
          role="alert"
          className="no-print rounded-xl border border-amber-300 bg-amber-50/95 p-4 text-sm text-amber-950"
        >
          <div className="flex items-start gap-2.5">
            <AlertTriangle
              className="mt-0.5 h-4 w-4 shrink-0 text-amber-700"
              aria-hidden="true"
            />
            <div>
              <p className="font-semibold">Catatan Pemeriksaan Administrasi Tahunan:</p>
              <ul className="mt-1 list-disc space-y-1 pl-4 text-xs leading-relaxed">
                {auditWarnings.map((warn, idx) => (
                  <li key={idx}>{warn}</li>
                ))}
              </ul>
            </div>
          </div>
        </div>
      )}

      {/* 3 Sub-Tabs Pratinjau */}
      <div
        role="tablist"
        aria-label="Pilih dokumen administrasi tahunan"
        className="glass-panel-subtle no-print grid grid-cols-1 gap-1 rounded-xl p-1 sm:inline-grid sm:grid-cols-3"
      >
        {[
          { id: 'atp' as const, label: 'CP, TP & ATP', icon: ListChecks },
          { id: 'prota' as const, label: 'Program Tahunan (Prota)', icon: FileText },
          { id: 'promes' as const, label: 'Program Semester (Promes)', icon: Table2 },
        ].map((tab) => {
          const Icon = tab.icon;
          const active = previewTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setPreviewTab(tab.id)}
              className={`inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2.5 text-xs font-semibold transition-colors whitespace-nowrap sm:text-sm ${
                active
                  ? 'bg-white text-indigo-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Icon className="h-4 w-4" aria-hidden="true" />
              <span>{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* =============================================================== */}
      {/* SUB-TAB 1: CP, TP & ATP                                         */}
      {/* =============================================================== */}
      {previewTab === 'atp' && (
        <article
          data-testid="annual-preview-atp"
          data-doc-theme={themeColor}
          className="print-document-sheet space-y-6 rounded-2xl border border-slate-200 bg-white p-6 shadow-sm sm:p-8"
        >
          <header
            className="border-b-2 pb-4 text-center"
            style={{ borderBottomColor: palette.primaryHex }}
          >
            <h3
              className="print-doc-title text-base font-bold tracking-tight sm:text-lg"
              style={{ color: palette.primaryHex }}
            >
              CAPAIAN PEMBELAJARAN, TUJUAN PEMBELAJARAN, DAN ALUR TUJUAN PEMBELAJARAN (CP–TP–ATP)
            </h3>
            <p className="mt-1 text-xs font-bold uppercase text-slate-900 sm:text-sm">
              {safeClean(resId?.subject_area)} · {safeClean(resMeta?.kelas)} · Tahun Ajaran{' '}
              {safeClean(resMeta?.tahun_ajaran)}
            </p>
            {isAnonymous ? (
              <p className="mt-0.5 text-xs font-medium text-slate-600">
                Alokasi Waktu: {jpPerWeekDisplay} JP/minggu (Ganjil {weeksGanjilDisplay} pekan ·
                Genap {weeksGenapDisplay} pekan)
              </p>
            ) : (
              <p className="mt-0.5 text-xs font-medium text-slate-600">
                {safeClean(resId?.school_name)} · Penyusun: {safeClean(resId?.full_name)} ({teacherNip})
              </p>
            )}
          </header>

          {/* Kotak CP Semester Ganjil & Genap */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
            <div
              className="rounded-xl border p-4"
              style={{
                backgroundColor: palette.tintHex,
                borderColor: palette.borderHex,
              }}
            >
              <h4
                className="text-xs font-bold uppercase tracking-wide"
                style={{ color: palette.primaryHex }}
              >
                Capaian Pembelajaran (CP) Semester Ganjil
              </h4>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-800">
                {safeClean(resDok?.cp_per_semester?.ganjil)}
              </p>
            </div>
            <div
              className="rounded-xl border p-4"
              style={{
                backgroundColor: palette.tintHex,
                borderColor: palette.borderHex,
              }}
            >
              <h4
                className="text-xs font-bold uppercase tracking-wide"
                style={{ color: palette.primaryHex }}
              >
                Capaian Pembelajaran (CP) Semester Genap
              </h4>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-800">
                {safeClean(resDok?.cp_per_semester?.genap)}
              </p>
            </div>
          </div>

          {/* Tabel Lengkap Pemetaan ATP */}
          <div
            className="overflow-x-auto rounded-xl border"
            style={{ borderColor: palette.borderHex }}
          >
            <table className="w-full min-w-[860px] border-collapse bg-white text-xs sm:text-sm">
              <thead
                data-testid="atp-table-head"
                style={{
                  backgroundColor: palette.primaryHex,
                  color: '#FFFFFF',
                }}
              >
                <tr>
                  <th
                    className="w-10 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    No
                  </th>
                  <th
                    className="w-20 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Kode TP
                  </th>
                  <th
                    className="w-24 border px-2.5 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Semester
                  </th>
                  <th
                    className="w-40 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Bab
                  </th>
                  <th
                    className="w-28 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Elemen
                  </th>
                  <th
                    className="border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Tujuan Pembelajaran
                  </th>
                  <th
                    className="w-40 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Materi Pokok
                  </th>
                  <th
                    className="w-14 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    JP
                  </th>
                  <th
                    className="w-44 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Dimensi Profil Lulusan
                  </th>
                </tr>
              </thead>
              <tbody>
                {atpRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={9}
                      className="border border-slate-200 px-4 py-6 text-center text-slate-500"
                    >
                      Belum ada data pemetaan ATP.
                    </td>
                  </tr>
                ) : (
                  atpRows.map((row, idx) => (
                    <tr key={`atp-row-${idx}`} className="align-top hover:bg-slate-50/70">
                      <td className="border border-slate-200 px-2.5 py-2.5 text-center tabular-nums text-slate-600">
                        {idx + 1}
                      </td>
                      <td
                        className="border border-slate-200 px-2.5 py-2.5 text-center font-semibold tabular-nums"
                        style={{ color: palette.primaryHex }}
                      >
                        {safeClean(row?.kode_tp)}
                      </td>
                      <td className="border border-slate-200 px-2.5 py-2.5 text-slate-800">
                        {safeClean(row?.semester)}
                      </td>
                      <td className="border border-slate-200 px-3 py-2.5 font-medium text-slate-900">
                        {safeClean(row?.bab)}
                      </td>
                      <td className="border border-slate-200 px-3 py-2.5 text-slate-700">
                        {safeClean(row?.elemen)}
                      </td>
                      <td className="border border-slate-200 px-3 py-2.5 leading-relaxed text-slate-800">
                        {cleanItem(row?.tujuan_pembelajaran) || '-'}
                      </td>
                      <td className="border border-slate-200 px-3 py-2.5 text-slate-700">
                        {safeClean(row?.materi_pokok)}
                      </td>
                      <td className="border border-slate-200 px-2.5 py-2.5 text-center font-bold tabular-nums text-slate-900">
                        {safeNumber(row?.alokasi_jp, 0)}
                      </td>
                      <td className="border border-slate-200 px-3 py-2.5 text-xs text-slate-700">
                        {toStringList(row?.dimensi_profil_lulusan).join(' · ') || '-'}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              <tfoot>
                <tr
                  className="font-bold"
                  style={{
                    backgroundColor: palette.tintHex,
                    color: palette.primaryHex,
                  }}
                >
                  <td
                    colSpan={7}
                    className="border px-3 py-2.5 text-right uppercase tracking-wide"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Total Alokasi Waktu ATP (1 Tahun Ajaran)
                  </td>
                  <td
                    data-testid="atp-total-jp"
                    className="border px-2.5 py-2.5 text-center tabular-nums"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {annualTotals.atpTotalJp} JP
                  </td>
                  <td
                    className="border px-3 py-2.5"
                    style={{ borderColor: palette.borderHex }}
                  />
                </tr>
              </tfoot>
            </table>
          </div>

          {renderSignatureBlock('atp-signature-block')}
        </article>
      )}

      {/* =============================================================== */}
      {/* SUB-TAB 2: PROGRAM TAHUNAN (PROTA)                              */}
      {/* =============================================================== */}
      {previewTab === 'prota' && (
        <article
          data-testid="annual-preview-prota"
          data-doc-theme={themeColor}
          className="print-document-sheet space-y-6 rounded-2xl border border-slate-200 bg-white p-6 shadow-sm sm:p-8"
        >
          <header
            className="border-b-2 pb-4 text-center"
            style={{ borderBottomColor: palette.primaryHex }}
          >
            <h3
              className="print-doc-title text-base font-bold tracking-tight sm:text-lg"
              style={{ color: palette.primaryHex }}
            >
              PROGRAM TAHUNAN (PROTA)
            </h3>
            <p className="mt-1 text-xs font-bold uppercase text-slate-900 sm:text-sm">
              {safeClean(resId?.subject_area)} · {safeClean(resMeta?.kelas)} · Tahun Ajaran{' '}
              {safeClean(resMeta?.tahun_ajaran)}
            </p>
            {isAnonymous ? (
              <p className="mt-0.5 text-xs font-medium text-slate-600">
                Alokasi Waktu: {jpPerWeekDisplay} JP/minggu (Ganjil {weeksGanjilDisplay} pekan ·
                Genap {weeksGenapDisplay} pekan)
              </p>
            ) : (
              <p className="mt-0.5 text-xs font-medium text-slate-600">
                {safeClean(resId?.school_name)} · Penyusun: {safeClean(resId?.full_name)} ({teacherNip})
              </p>
            )}
          </header>

          <div
            className="overflow-x-auto rounded-xl border"
            style={{ borderColor: palette.borderHex }}
          >
            <table className="w-full min-w-[720px] border-collapse bg-white text-xs sm:text-sm">
              <thead
                style={{
                  backgroundColor: palette.primaryHex,
                  color: '#FFFFFF',
                }}
              >
                <tr>
                  <th
                    className="w-10 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    No
                  </th>
                  <th
                    className="w-24 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Semester
                  </th>
                  <th
                    className="w-48 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Bab / Kegiatan
                  </th>
                  <th
                    className="w-28 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Kode TP
                  </th>
                  <th
                    className="border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Ringkasan Materi
                  </th>
                  <th
                    className="w-24 border px-2.5 py-2.5 text-center font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Alokasi JP
                  </th>
                  <th
                    className="w-40 border px-3 py-2.5 text-left font-semibold"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Keterangan
                  </th>
                </tr>
              </thead>
              <tbody>
                {protaGanjil.map((row, idx) => (
                  <tr key={`prota-ganjil-${idx}`} className="align-top hover:bg-slate-50/70">
                    <td className="border border-slate-200 px-2.5 py-2.5 text-center tabular-nums text-slate-600">
                      {idx + 1}
                    </td>
                    <td
                      className="border border-slate-200 px-3 py-2.5 font-medium"
                      style={{ color: palette.primaryHex }}
                    >
                      Ganjil
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 font-semibold text-slate-900">
                      {safeClean(row?.bab)}
                    </td>
                    <td
                      className="border border-slate-200 px-2.5 py-2.5 text-center font-semibold tabular-nums"
                      style={{ color: palette.primaryHex }}
                    >
                      {safeClean(row?.kode_tp_terkait)}
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 leading-relaxed text-slate-800">
                      {safeClean(row?.ringkasan_materi)}
                    </td>
                    <td className="border border-slate-200 px-2.5 py-2.5 text-center font-bold tabular-nums text-slate-900">
                      {safeNumber(row?.alokasi_jp, 0)} JP
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 text-xs text-slate-700">
                      {safeClean(row?.keterangan)}
                    </td>
                  </tr>
                ))}

                <tr
                  className="font-bold"
                  style={{
                    backgroundColor: palette.tintHex,
                    color: palette.primaryHex,
                  }}
                >
                  <td
                    colSpan={5}
                    className="border px-3 py-2.5 text-right"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Subtotal JP Semester Ganjil
                  </td>
                  <td
                    data-testid="prota-subtotal-ganjil"
                    className="border px-2.5 py-2.5 text-center tabular-nums"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {annualTotals.protaGanjilJp} JP
                  </td>
                  <td
                    className="border px-3 py-2.5"
                    style={{ borderColor: palette.borderHex }}
                  />
                </tr>

                {protaGenap.map((row, idx) => (
                  <tr key={`prota-genap-${idx}`} className="align-top hover:bg-slate-50/70">
                    <td className="border border-slate-200 px-2.5 py-2.5 text-center tabular-nums text-slate-600">
                      {protaGanjil.length + idx + 1}
                    </td>
                    <td
                      className="border border-slate-200 px-3 py-2.5 font-medium"
                      style={{ color: palette.primaryHex }}
                    >
                      Genap
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 font-semibold text-slate-900">
                      {safeClean(row?.bab)}
                    </td>
                    <td
                      className="border border-slate-200 px-2.5 py-2.5 text-center font-semibold tabular-nums"
                      style={{ color: palette.primaryHex }}
                    >
                      {safeClean(row?.kode_tp_terkait)}
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 leading-relaxed text-slate-800">
                      {safeClean(row?.ringkasan_materi)}
                    </td>
                    <td className="border border-slate-200 px-2.5 py-2.5 text-center font-bold tabular-nums text-slate-900">
                      {safeNumber(row?.alokasi_jp, 0)} JP
                    </td>
                    <td className="border border-slate-200 px-3 py-2.5 text-xs text-slate-700">
                      {safeClean(row?.keterangan)}
                    </td>
                  </tr>
                ))}

                <tr
                  className="font-bold"
                  style={{
                    backgroundColor: palette.tintHex,
                    color: palette.primaryHex,
                  }}
                >
                  <td
                    colSpan={5}
                    className="border px-3 py-2.5 text-right"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Subtotal JP Semester Genap
                  </td>
                  <td
                    data-testid="prota-subtotal-genap"
                    className="border px-2.5 py-2.5 text-center tabular-nums"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {annualTotals.protaGenapJp} JP
                  </td>
                  <td
                    className="border px-3 py-2.5"
                    style={{ borderColor: palette.borderHex }}
                  />
                </tr>
              </tbody>
              <tfoot>
                <tr
                  className="font-bold"
                  style={{
                    backgroundColor: palette.tintHex,
                    color: palette.primaryHex,
                  }}
                >
                  <td
                    colSpan={5}
                    className="border px-3 py-3 text-right uppercase tracking-wide"
                    style={{ borderColor: palette.borderHex }}
                  >
                    Total JP 1 Tahun Ajaran
                  </td>
                  <td
                    data-testid="prota-total-tahun"
                    className="border px-2.5 py-3 text-center tabular-nums"
                    style={{ borderColor: palette.borderHex }}
                  >
                    {annualTotals.protaTotalJp} JP
                  </td>
                  <td
                    className="border px-3 py-3"
                    style={{ borderColor: palette.borderHex }}
                  />
                </tr>
              </tfoot>
            </table>
          </div>

          {renderSignatureBlock('prota-signature-block')}
        </article>
      )}

      {/* =============================================================== */}
      {/* SUB-TAB 3: PROGRAM SEMESTER (PROMES GANJIL & GENAP)             */}
      {/* =============================================================== */}
      {previewTab === 'promes' && (
        <article
          data-testid="annual-preview-promes"
          data-doc-theme={themeColor}
          className="print-document-sheet space-y-8 rounded-2xl border border-slate-200 bg-white p-6 shadow-sm sm:p-8"
        >
          {renderPromesMatrix(
            'Ganjil',
            ganjilMonths,
            promesGanjilRows,
            annualTotals.promesGanjilTotalJp,
            annualTotals.promesGanjilWeekTotals,
            weeksGanjilDisplay,
          )}
          {renderPromesMatrix(
            'Genap',
            genapMonths,
            promesGenapRows,
            annualTotals.promesGenapTotalJp,
            annualTotals.promesGenapWeekTotals,
            weeksGenapDisplay,
          )}
        </article>
      )}
    </section>
  );
}
