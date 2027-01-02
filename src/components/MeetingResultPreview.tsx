import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ClipboardCheck,
  Clock,
  FileDown,
  FileText,
  HelpCircle,
  Layers,
  Loader2,
  Printer,
  ShieldAlert,
} from 'lucide-react';
import type {
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
} from '../types';
import {
  cleanItem,
  extractLkmTasks,
  extractMeetingJp,
  formatNipDisplay,
  normalizeMiskonsepsiItem,
  toDisplayText,
  toStringList,
} from '../utils/helpers';
import {
  downloadFullChapterRppmDocx,
  downloadLkmOnlyDocx,
} from '../utils/DocxBuilder';
import { DocThemeColorPicker, useDocThemeColor } from './DocThemeColorPicker';

interface MeetingResultPreviewProps {
  rppmHeader: GenerateRppmHeaderResponse | null;
  meetings: GeneratedMeetingResponse[];
  autoDownloadedFilename: string | null;
  onNotify: (type: 'success' | 'error' | 'info', text: string) => void;
}

function safeCleanText(value: unknown, fallback = '-'): string {
  const text = toDisplayText(value, '').replace(/\$/g, '').trim();
  return text.length > 0 ? text : fallback;
}

export function MeetingResultPreview({
  rppmHeader,
  meetings,
  autoDownloadedFilename,
  onNotify,
}: MeetingResultPreviewProps) {
  const [subTab, setSubTab] = useState<'formal' | 'runsheet'>('formal');
  const [runSheetIndex, setRunSheetIndex] = useState(0);
  const [downloadingFull, setDownloadingFull] = useState(false);
  const [downloadingLkm, setDownloadingLkm] = useState(false);
  const { themeColor, palette, setThemeColor } = useDocThemeColor();

  const combinedWarnings = useMemo(() => {
    const seen = new Set<string>();
    const out: string[] = [];
    const addList = (raw: unknown) => {
      for (const item of toStringList(raw)) {
        const key = item.toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          out.push(item);
        }
      }
    };
    addList(rppmHeader?.audit_warnings);
    for (const m of meetings) {
      addList(m.audit_warnings);
    }
    return out;
  }, [rppmHeader, meetings]);

  if (meetings.length === 0) return null;

  const firstMeeting = meetings[0];
  const id = rppmHeader?.identitas_terkunci ?? firstMeeting.identitas_terkunci;
  const isAnonymous = Boolean(id?.is_anonymous);
  const metaBab = rppmHeader?.metadata_bab;
  const kerangka = rppmHeader?.kerangka_bab;
  const firstMeta = firstMeeting.metadata_sesi;

  const babTitle = safeCleanText(
    metaBab?.bab || firstMeta?.bab || firstMeeting.perangkat?.judul_perangkat,
    '-',
  );
  const kelas = safeCleanText(metaBab?.kelas || firstMeta?.kelas, '-');
  const kelasAnonymous = metaBab?.grade_level
    ? `Kelas ${metaBab.grade_level}`
    : kelas;
  const fase = safeCleanText(metaBab?.fase, 'D');
  const semester = safeCleanText(
    metaBab?.semester || rppmHeader?.app_settings?.active_semester || firstMeta?.semester,
    '-',
  );
  const tahunAjaran = safeCleanText(
    metaBab?.tahun_ajaran ||
      rppmHeader?.app_settings?.academic_year ||
      firstMeta?.tahun_ajaran,
    '-',
  );
  const tanggalDibuat = safeCleanText(
    metaBab?.tanggal_dibuat || firstMeta?.tanggal_dibuat,
    '-',
  );
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);
  const principalNip = formatNipDisplay(id?.principal_nip_type, id?.principal_nip);

  const alokasiRingkas = safeCleanText(
    metaBab?.alokasi_waktu_ringkas,
    `${meetings.length} kali pertemuan`,
  );
  const rincianJp = safeCleanText(metaBab?.rincian_jp, '');
  const alokasiGabungan =
    rincianJp && rincianJp !== '-' ? `${alokasiRingkas} (${rincianJp})` : alokasiRingkas;

  const kesiapan = kerangka?.identifikasi_kesiapan_murid;
  const karakteristik = kerangka?.karakteristik_materi;
  const nilaiKarakter = Array.isArray(karakteristik?.integrasi_nilai_karakter)
    ? karakteristik.integrasi_nilai_karakter
    : [];
  const dimensiList = Array.isArray(kerangka?.dimensi_profil_lulusan)
    ? kerangka.dimensi_profil_lulusan
    : [];
  const lintasList = Array.isArray(kerangka?.lintas_disiplin_ilmu)
    ? kerangka.lintas_disiplin_ilmu
    : [];
  const rencanaPertemuan = Array.isArray(kerangka?.rencana_pertemuan)
    ? kerangka.rencana_pertemuan
    : [];
  const kp = kerangka?.kerangka_pembelajaran;
  const asesmenBab = kerangka?.asesmen_bab;
  const diagnostikList = toStringList(asesmenBab?.diagnostik);
  const formatifList = toStringList(asesmenBab?.formatif);
  const soalPg = Array.isArray(asesmenBab?.soal_pilihan_ganda)
    ? asesmenBab.soal_pilihan_ganda
    : [];
  const soalUraian = Array.isArray(asesmenBab?.soal_uraian)
    ? asesmenBab.soal_uraian
    : [];
  const digitalList = toStringList(kp?.pemanfaatan_digital);

  // Active meeting for Run-Sheet tab
  const safeRunSheetIndex = Math.min(runSheetIndex, meetings.length - 1);
  const activeRunMeeting = meetings[safeRunSheetIndex];
  const activeRunMeta = activeRunMeeting.metadata_sesi;
  const activeRunPerangkat = activeRunMeeting.perangkat;
  const activeRunLp = activeRunPerangkat?.langkah_pembelajaran;
  const activeRunNum = activeRunMeta?.pertemuan_ke ?? safeRunSheetIndex + 1;
  const activeRunTotal = activeRunMeta?.total_pertemuan ?? meetings.length;
  const activeRunPemantik = toStringList(activeRunPerangkat?.pertanyaan_pemantik);
  const activeRunMiskonsepsi = (
    Array.isArray(activeRunPerangkat?.antisipasi_miskonsepsi)
      ? activeRunPerangkat.antisipasi_miskonsepsi
      : activeRunPerangkat?.antisipasi_miskonsepsi
        ? [activeRunPerangkat.antisipasi_miskonsepsi]
        : []
  )
    .map((item) => normalizeMiskonsepsiItem(item))
    .filter((item): item is NonNullable<typeof item> => item !== null)
    .map((item) => ({
      miskonsepsi: cleanItem(item.miskonsepsi),
      cara_meluruskan: item.cara_meluruskan ? cleanItem(item.cara_meluruskan) : undefined,
    }))
    .filter((item) => item.miskonsepsi.length > 0);

  async function handleDownloadFull() {
    setDownloadingFull(true);
    try {
      const filename = await downloadFullChapterRppmDocx(
        rppmHeader,
        meetings,
        themeColor,
      );
      onNotify('success', `Berhasil mengunduh ${filename}`);
    } catch {
      onNotify('error', 'Gagal mengunduh dokumen RPPM lengkap 1 Bab (.docx).');
    } finally {
      setDownloadingFull(false);
    }
  }

  async function handleDownloadLkmOnly() {
    setDownloadingLkm(true);
    try {
      const filename = await downloadLkmOnlyDocx(
        rppmHeader,
        meetings,
        themeColor,
      );
      onNotify('success', `Berhasil mengunduh ${filename}`);
    } catch {
      onNotify('error', 'Gagal mengunduh Lampiran LKM (.docx).');
    } finally {
      setDownloadingLkm(false);
    }
  }

  return (
    <section
      aria-label="Hasil Perangkat RPPM 1 Bab & LKM"
      data-testid="meetings-preview-section"
      className="mt-8 space-y-5"
    >
      {/* Green Completion & No-Server-Storage Reminder Banner */}
      <div className="no-print rounded-2xl border border-emerald-200/90 bg-emerald-50/90 p-5 backdrop-blur-md">
        <div className="flex flex-col gap-4">
          <div className="flex items-start gap-3">
            <CheckCircle2
              className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600"
              aria-hidden="true"
            />
            <div className="min-w-0">
              <h2 className="text-sm font-bold text-emerald-950 sm:text-base">
                RPPM 1 Bab Utuh ({meetings.length} Pertemuan) &amp; Semua LKM selesai disusun!
              </h2>
              <p className="mt-1 text-xs leading-relaxed text-emerald-900">
                Dokumen tidak disimpan di server. File Word (.docx) telah diunduh otomatis ke perangkat Anda — simpan file tersebut atau gunakan tombol unduh di bawah ini sebelum menutup halaman.
              </p>
              {autoDownloadedFilename && (
                <p className="mt-1.5 break-all text-xs text-emerald-800">
                  File otomatis terunduh:{' '}
                  <strong className="font-semibold">{autoDownloadedFilename}</strong>
                </p>
              )}
            </div>
          </div>

          <DocThemeColorPicker value={themeColor} onChange={setThemeColor} />

          {/* 3 Primary Action Buttons */}
          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={() => void handleDownloadFull()}
              disabled={downloadingFull}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-900 px-4 py-2.5 text-xs font-semibold text-white shadow-xs transition-colors hover:bg-indigo-800 disabled:opacity-60 whitespace-nowrap sm:text-sm"
            >
              {downloadingFull ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <FileDown className="h-4 w-4" aria-hidden="true" />
              )}
              <span>Unduh RPPM Lengkap 1 Bab + Semua LKM (.docx)</span>
            </button>

            <button
              type="button"
              onClick={() => void handleDownloadLkmOnly()}
              disabled={downloadingLkm}
              className="inline-flex items-center gap-2 rounded-xl border border-emerald-300 bg-white px-4 py-2.5 text-xs font-semibold text-emerald-900 transition-colors hover:bg-emerald-100/70 disabled:opacity-60 whitespace-nowrap sm:text-sm"
            >
              {downloadingLkm ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <Layers className="h-4 w-4" aria-hidden="true" />
              )}
              <span>Unduh Lampiran Semua LKM Saja (.docx)</span>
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

      {/* Combined Yellow Audit Warnings Box */}
      {combinedWarnings.length > 0 && (
        <div
          role="alert"
          data-testid="combined-audit-warnings"
          className="no-print rounded-xl border border-amber-300 bg-amber-50/95 p-4 text-sm text-amber-950"
        >
          <div className="flex items-start gap-2.5">
            <AlertTriangle
              className="mt-0.5 h-4 w-4 shrink-0 text-amber-700"
              aria-hidden="true"
            />
            <div>
              <p className="font-semibold">
                Catatan Pemeriksaan Kualitas RPPM (1 Bab):
              </p>
              <ul className="mt-1.5 list-disc space-y-1 pl-4 text-xs leading-relaxed">
                {combinedWarnings.map((warn, idx) => (
                  <li key={idx}>{warn}</li>
                ))}
              </ul>
            </div>
          </div>
        </div>
      )}

      {/* 2 Sub-Tabs: Dokumen Resmi RPPM (1 Bab Utuh) vs Panduan Mengajar (Run-Sheet) */}
      <div
        role="tablist"
        aria-label="Mode pratinjau RPPM 1 Bab"
        className="glass-panel-subtle no-print grid grid-cols-1 gap-1 rounded-xl p-1 sm:inline-grid sm:grid-cols-2"
      >
        <button
          type="button"
          role="tab"
          aria-selected={subTab === 'formal'}
          onClick={() => setSubTab('formal')}
          className={`inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2.5 text-xs font-semibold transition-colors whitespace-nowrap sm:text-sm ${
            subTab === 'formal'
              ? 'bg-white text-indigo-900 shadow-xs'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <FileText className="h-4 w-4" aria-hidden="true" />
          <span>Dokumen Resmi RPPM (1 Bab Utuh)</span>
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={subTab === 'runsheet'}
          onClick={() => setSubTab('runsheet')}
          className={`inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2.5 text-xs font-semibold transition-colors whitespace-nowrap sm:text-sm ${
            subTab === 'runsheet'
              ? 'bg-white text-indigo-900 shadow-xs'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <ClipboardCheck className="h-4 w-4" aria-hidden="true" />
          <span>Panduan Mengajar (Run-Sheet)</span>
        </button>
      </div>

      {/* ================================================================= */}
      {/* SUB-TAB 1: DOKUMEN RESMI RPPM (1 BAB UTUH)                        */}
      {/* ================================================================= */}
      {subTab === 'formal' && (
        <article
          data-testid="formal-rppm-document"
          data-doc-theme={themeColor}
          className="print-document-sheet space-y-7 rounded-2xl border border-slate-200 bg-white p-6 shadow-sm sm:p-10"
        >
          {/* KOP JUDUL DOKUMEN (1 kali di atas) */}
          <header
            className="border-b-2 pb-4 text-center"
            style={{ borderBottomColor: palette.primaryHex }}
          >
            <h3
              className="print-doc-title text-lg font-bold tracking-tight sm:text-xl"
              style={{ color: palette.primaryHex }}
            >
              RENCANA PELAKSANAAN PEMBELAJARAN MENDALAM (RPPM)
            </h3>
            <p className="mt-1 text-sm font-bold uppercase text-slate-900">
              MATA PELAJARAN: {safeCleanText(id?.subject_area)} | {babTitle}
            </p>
            {!isAnonymous && (
              <p className="mt-1 text-xs font-semibold uppercase tracking-wide text-slate-600">
                {safeCleanText(id?.school_name)}
              </p>
            )}
          </header>

          {/* =============================================================== */}
          {/* BAGIAN I. IDENTIFIKASI                                          */}
          {/* =============================================================== */}
          <section className="space-y-5">
            <div
              data-testid="rppm-banner-1"
              className="rounded-lg px-4 py-2 text-sm font-bold tracking-wide text-white"
              style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
            >
              BAGIAN I. IDENTIFIKASI
            </div>

            {/* A. IDENTITAS RPPM */}
            <div className="space-y-2.5">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                A. IDENTITAS RPPM
              </h4>
              <div className="overflow-x-auto">
                <table
                  data-testid="formal-identity-table"
                  className="w-full border-collapse border text-sm"
                  style={{ borderColor: palette.borderHex }}
                >
                  <tbody>
                    {(isAnonymous
                      ? [
                          ['Mata Pelajaran', safeCleanText(id?.subject_area)],
                          [
                            'Kelas / Fase / Semester',
                            `${kelasAnonymous} / Fase ${fase} / Semester ${semester}`,
                          ],
                          ['Alokasi Waktu', alokasiGabungan],
                          ['Tahun Ajaran', tahunAjaran],
                        ]
                      : [
                          ['Nama Sekolah', safeCleanText(id?.school_name)],
                          ['Nama Penyusun', `${safeCleanText(id?.full_name)} (${teacherNip})`],
                          ['Mata Pelajaran', safeCleanText(id?.subject_area)],
                          [
                            'Kelas / Rombel / Fase / Semester',
                            `${kelas} / Fase ${fase} / Semester ${semester}`,
                          ],
                          ['Alokasi Waktu', alokasiGabungan],
                          ['Tahun Ajaran', tahunAjaran],
                        ]
                    ).map(([label, value]) => (
                      <tr
                        key={label}
                        className="border-b"
                        style={{ borderColor: palette.borderHex }}
                      >
                        <th
                          className="w-1/3 border-r px-3.5 py-2.5 text-left font-semibold text-slate-900"
                          style={{
                            backgroundColor: palette.tintHex,
                            borderColor: palette.borderHex,
                          }}
                        >
                          {label}
                        </th>
                        <td
                          data-testid={
                            label === 'Alokasi Waktu' ? 'formal-alokasi-waktu' : undefined
                          }
                          className="px-3.5 py-2.5 text-slate-900"
                        >
                          {value}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* B. IDENTIFIKASI KESIAPAN MURID */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                B. IDENTIFIKASI KESIAPAN MURID
              </h4>
              <dl className="space-y-1.5 text-sm leading-relaxed text-slate-800">
                <div>
                  <dt className="inline font-semibold text-slate-900">Pengetahuan Awal: </dt>
                  <dd className="inline">{safeCleanText(kesiapan?.pengetahuan_awal)}</dd>
                </div>
                <div>
                  <dt className="inline font-semibold text-slate-900">Minat: </dt>
                  <dd className="inline">{safeCleanText(kesiapan?.minat)}</dd>
                </div>
                <div>
                  <dt className="inline font-semibold text-slate-900">Latar Belakang: </dt>
                  <dd className="inline">{safeCleanText(kesiapan?.latar_belakang)}</dd>
                </div>
                <div className="pt-1">
                  <dt className="font-semibold text-slate-900">Kebutuhan Belajar Murid:</dt>
                  <dd className="mt-1 pl-4">
                    <ul className="list-disc space-y-1 pl-4">
                      <li>
                        <strong className="font-semibold text-slate-900">Visual: </strong>
                        {safeCleanText(kesiapan?.kebutuhan_belajar?.visual)}
                      </li>
                      <li>
                        <strong className="font-semibold text-slate-900">Auditori: </strong>
                        {safeCleanText(kesiapan?.kebutuhan_belajar?.auditori)}
                      </li>
                      <li>
                        <strong className="font-semibold text-slate-900">Kinestetik: </strong>
                        {safeCleanText(kesiapan?.kebutuhan_belajar?.kinestetik)}
                      </li>
                    </ul>
                  </dd>
                </div>
              </dl>
            </div>

            {/* C. KARAKTERISTIK MATERI PELAJARAN */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                C. KARAKTERISTIK MATERI PELAJARAN
              </h4>
              <dl className="space-y-1.5 text-sm leading-relaxed text-slate-800">
                <div>
                  <dt className="font-semibold text-slate-900">Jenis Pengetahuan:</dt>
                  <dd className="mt-1 pl-4">
                    <ul className="list-disc space-y-1 pl-4">
                      <li>
                        <strong className="font-semibold text-slate-900">Konseptual: </strong>
                        {safeCleanText(karakteristik?.jenis_pengetahuan?.konseptual)}
                      </li>
                      <li>
                        <strong className="font-semibold text-slate-900">Prosedural: </strong>
                        {safeCleanText(karakteristik?.jenis_pengetahuan?.prosedural)}
                      </li>
                    </ul>
                  </dd>
                </div>
                <div>
                  <dt className="inline font-semibold text-slate-900">
                    Relevansi dengan Kehidupan Nyata Murid:{' '}
                  </dt>
                  <dd className="inline">
                    {safeCleanText(karakteristik?.relevansi_kehidupan_nyata)}
                  </dd>
                </div>
                <div>
                  <dt className="inline font-semibold text-slate-900">Tingkat Kesulitan: </dt>
                  <dd className="inline">{safeCleanText(karakteristik?.tingkat_kesulitan)}</dd>
                </div>
                <div>
                  <dt className="inline font-semibold text-slate-900">Struktur Materi: </dt>
                  <dd className="inline">{safeCleanText(karakteristik?.struktur_materi)}</dd>
                </div>
                <div className="pt-1">
                  <dt className="font-semibold text-slate-900">Integrasi Nilai &amp; Karakter:</dt>
                  <dd className="mt-1">
                    {nilaiKarakter.length > 0 ? (
                      <ul className="list-disc space-y-1 pl-5">
                        {nilaiKarakter.map((item, idx) => (
                          <li key={idx}>
                            <strong className="font-semibold text-slate-900">
                              {safeCleanText(item?.nilai)}:{' '}
                            </strong>
                            {safeCleanText(item?.deskripsi)}
                          </li>
                        ))}
                      </ul>
                    ) : (
                      <span className="text-slate-600">-</span>
                    )}
                  </dd>
                </div>
              </dl>
            </div>

            {/* D. DIMENSI PROFIL LULUSAN */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                D. DIMENSI PROFIL LULUSAN
              </h4>
              {dimensiList.length > 0 ? (
                <ol className="list-decimal space-y-1.5 pl-5 text-sm leading-relaxed text-slate-800">
                  {dimensiList.map((item, idx) => {
                    if (typeof item === 'string') {
                      return <li key={idx}>{cleanItem(item)}</li>;
                    }
                    const dimName = cleanItem(item?.dimensi);
                    const dimDesc = cleanItem(item?.deskripsi);
                    return (
                      <li key={idx}>
                        {dimName && (
                          <strong className="font-semibold text-slate-900">
                            {dimName}:{' '}
                          </strong>
                        )}
                        {dimDesc || '-'}
                      </li>
                    );
                  })}
                </ol>
              ) : (
                <p className="text-sm text-slate-600">
                  {toStringList(firstMeeting.perangkat?.dimensi_profil_lulusan).join(' · ') ||
                    '-'}
                </p>
              )}
            </div>
          </section>

          {/* =============================================================== */}
          {/* BAGIAN II. DESAIN PEMBELAJARAN                                  */}
          {/* =============================================================== */}
          <section className="space-y-5">
            <div
              className="rounded-lg px-4 py-2 text-sm font-bold tracking-wide text-white"
              style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
            >
              BAGIAN II. DESAIN PEMBELAJARAN
            </div>

            {/* A. CAPAIAN PEMBELAJARAN (CP) */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                A. CAPAIAN PEMBELAJARAN (CP)
              </h4>
              <div
                data-testid="formal-cp-text"
                className="space-y-1.5 text-sm leading-relaxed text-slate-800"
              >
                {safeCleanText(kerangka?.cp_fokus_bab || metaBab?.cp_text)
                  .split(/\r?\n/)
                  .map((line) => line.trim())
                  .filter(Boolean)
                  .map((line, idx) => {
                    const colonIdx = line.indexOf(':');
                    if (colonIdx > 0 && colonIdx <= 42) {
                      const prefix = line.slice(0, colonIdx + 1);
                      const rest = line.slice(colonIdx + 1).trim();
                      return (
                        <p key={idx}>
                          <strong className="font-semibold text-slate-900">
                            {prefix}
                          </strong>{' '}
                          {rest}
                        </p>
                      );
                    }
                    return <p key={idx}>{line}</p>;
                  })}
              </div>
            </div>

            {/* B. LINTAS DISIPLIN ILMU */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                B. LINTAS DISIPLIN ILMU
              </h4>
              {lintasList.length > 0 ? (
                <ul className="list-disc space-y-1.5 pl-5 text-sm leading-relaxed text-slate-800">
                  {lintasList.map((item, idx) => {
                    if (typeof item === 'string') {
                      return <li key={idx}>{cleanItem(item)}</li>;
                    }
                    return (
                      <li key={idx}>
                        <strong className="font-semibold text-slate-900">
                          {safeCleanText(item?.mata_pelajaran)}:{' '}
                        </strong>
                        {safeCleanText(item?.keterkaitan)}
                      </li>
                    );
                  })}
                </ul>
              ) : (
                <p className="text-sm text-slate-600">-</p>
              )}
            </div>

            {/* C. TUJUAN PEMBELAJARAN (PER PERTEMUAN) */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                C. TUJUAN PEMBELAJARAN
              </h4>
              {rencanaPertemuan.length > 0 ? (
                <ol className="list-decimal space-y-2 pl-5 text-sm leading-relaxed text-slate-800">
                  {rencanaPertemuan.map((plan, idx) => {
                    const num = plan?.pertemuan_ke ?? idx + 1;
                    const jp = plan?.alokasi_jp ?? extractMeetingJp(meetings[idx]);
                    return (
                      <li key={idx}>
                        <strong className="font-semibold text-slate-900">
                          Pertemuan {num}
                          {jp ? ` (${jp} JP)` : ''}:{' '}
                        </strong>
                        <span>{cleanItem(plan?.tujuan_pembelajaran) || '-'}</span>
                        {plan?.topik_pertemuan && (
                          <span className="ml-1 text-xs text-slate-600">
                            (Fokus: {cleanItem(plan.topik_pertemuan)})
                          </span>
                        )}
                      </li>
                    );
                  })}
                </ol>
              ) : (
                <ol className="list-decimal space-y-2 pl-5 text-sm leading-relaxed text-slate-800">
                  {meetings.map((m, idx) => {
                    const num = m.metadata_sesi?.pertemuan_ke ?? idx + 1;
                    const jp = extractMeetingJp(m);
                    const tpList = toStringList(m.perangkat?.tujuan_pembelajaran);
                    return (
                      <li key={idx}>
                        <strong className="font-semibold text-slate-900">
                          Pertemuan {num}
                          {jp ? ` (${jp} JP)` : ''}:{' '}
                        </strong>
                        {tpList.join('; ') || '-'}
                      </li>
                    );
                  })}
                </ol>
              )}
            </div>

            {/* D. TOPIK PEMBELAJARAN KONTEKSTUAL */}
            <div className="space-y-2">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                D. TOPIK PEMBELAJARAN KONTEKSTUAL
              </h4>
              <p className="text-sm leading-relaxed text-slate-800">
                {safeCleanText(kerangka?.topik_pembelajaran_kontekstual, babTitle)}
              </p>
            </div>

            {/* E. KERANGKA PEMBELAJARAN (1-4) */}
            <div className="space-y-3">
              <h4
                className="border-b pb-1 text-sm font-bold"
                style={{ color: palette.primaryHex, borderBottomColor: palette.borderHex }}
              >
                E. KERANGKA PEMBELAJARAN
              </h4>

              <div className="space-y-3 pl-1 text-sm leading-relaxed text-slate-800">
                <div>
                  <p className="font-bold text-slate-900">1. Praktik Pedagogis</p>
                  <ul className="mt-1 list-disc space-y-1 pl-5">
                    <li>
                      <strong className="font-semibold text-slate-900">Model Pembelajaran: </strong>
                      {safeCleanText(
                        kp?.praktik_pedagogis?.model_pembelajaran ||
                          firstMeeting.perangkat?.praktik_pedagogis?.model_atau_metode,
                      )}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">
                        Pendekatan Deep Learning:{' '}
                      </strong>
                      <span>
                        <em>Mindful</em>:{' '}
                        {safeCleanText(kp?.praktik_pedagogis?.pendekatan_deep_learning?.mindful)};{' '}
                        <em>Meaningful</em>:{' '}
                        {safeCleanText(kp?.praktik_pedagogis?.pendekatan_deep_learning?.meaningful)};{' '}
                        <em>Joyful</em>:{' '}
                        {safeCleanText(kp?.praktik_pedagogis?.pendekatan_deep_learning?.joyful)}
                      </span>
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">Metode Pembelajaran: </strong>
                      {safeCleanText(kp?.praktik_pedagogis?.metode_pembelajaran)}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">
                        Strategi Diferensiasi:{' '}
                      </strong>
                      <span>
                        Konten: {safeCleanText(kp?.praktik_pedagogis?.strategi_diferensiasi?.konten)}
                        {' · '}Proses:{' '}
                        {safeCleanText(kp?.praktik_pedagogis?.strategi_diferensiasi?.proses)}
                        {' · '}Produk:{' '}
                        {safeCleanText(kp?.praktik_pedagogis?.strategi_diferensiasi?.produk)}
                      </span>
                    </li>
                  </ul>
                </div>

                <div>
                  <p className="font-bold text-slate-900">2. Kemitraan Pembelajaran</p>
                  <ul className="mt-1 list-disc space-y-1 pl-5">
                    <li>
                      <strong className="font-semibold text-slate-900">Lingkungan Sekolah: </strong>
                      {safeCleanText(kp?.kemitraan_pembelajaran?.lingkungan_sekolah)}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">
                        Lingkungan Masyarakat:{' '}
                      </strong>
                      {safeCleanText(kp?.kemitraan_pembelajaran?.lingkungan_masyarakat)}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">Mitra Pendukung: </strong>
                      {safeCleanText(kp?.kemitraan_pembelajaran?.mitra_pendukung)}
                    </li>
                  </ul>
                </div>

                <div>
                  <p className="font-bold text-slate-900">3. Lingkungan Belajar</p>
                  <ul className="mt-1 list-disc space-y-1 pl-5">
                    <li>
                      <strong className="font-semibold text-slate-900">Ruang Fisik: </strong>
                      {safeCleanText(kp?.lingkungan_belajar?.ruang_fisik)}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">
                        Ruang Virtual / Luring:{' '}
                      </strong>
                      {safeCleanText(kp?.lingkungan_belajar?.ruang_virtual_atau_luring)}
                    </li>
                    <li>
                      <strong className="font-semibold text-slate-900">Budaya Belajar: </strong>
                      {safeCleanText(kp?.lingkungan_belajar?.budaya_belajar)}
                    </li>
                  </ul>
                </div>

                <div>
                  <p className="font-bold text-slate-900">4. Pemanfaatan Digital</p>
                  {digitalList.length > 0 ? (
                    <ul className="mt-1 list-disc space-y-1 pl-5">
                      {digitalList.map((d, idx) => (
                        <li key={idx}>{d}</li>
                      ))}
                    </ul>
                  ) : (
                    <p className="mt-1 pl-5 text-slate-600">-</p>
                  )}
                </div>
              </div>
            </div>
          </section>

          {/* =============================================================== */}
          {/* BAGIAN III. LANGKAH-LANGKAH PEMBELAJARAN BERDIFERENSIASI        */}
          {/* =============================================================== */}
          <section className="space-y-6">
            <div
              className="rounded-lg px-4 py-2 text-sm font-bold tracking-wide text-white"
              style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
            >
              BAGIAN III. LANGKAH-LANGKAH PEMBELAJARAN BERDIFERENSIASI
            </div>

            {meetings.map((meeting, idx) => {
              const mNum = meeting.metadata_sesi?.pertemuan_ke ?? idx + 1;
              const mJp = extractMeetingJp(meeting);
              const mAlokasi = safeCleanText(
                meeting.metadata_sesi?.alokasi_waktu,
                mJp ? `${mJp} JP` : '-',
              );
              const perangkat = meeting.perangkat;
              const subtopik = safeCleanText(
                perangkat?.subtopik_pertemuan ||
                  rencanaPertemuan[idx]?.topik_pertemuan ||
                  perangkat?.judul_perangkat,
                `Pertemuan ${mNum}`,
              );
              const lp = perangkat?.langkah_pembelajaran;
              const pemantikList = toStringList(perangkat?.pertanyaan_pemantik);
              const ceklisRows = Array.isArray(perangkat?.asesmen?.ceklis_observasi_cepat)
                ? perangkat.asesmen.ceklis_observasi_cepat
                : [];
              const miskonsepsiList = toStringList(perangkat?.antisipasi_miskonsepsi);

              return (
                <div
                  key={`bagian-3-pertemuan-${mNum}`}
                  data-testid={`formal-meeting-block-${mNum}`}
                  className="space-y-4 rounded-xl border bg-slate-50/40 p-4 sm:p-5"
                  style={{ borderColor: palette.borderHex }}
                >
                  <div
                    className="flex flex-wrap items-center justify-between gap-2 border-b pb-2"
                    style={{ borderBottomColor: palette.borderHex }}
                  >
                    <h4
                      className="text-sm font-bold sm:text-base"
                      style={{ color: palette.primaryHex }}
                    >
                      PERTEMUAN KE-{mNum}: {subtopik}
                    </h4>
                    <span
                      className="rounded-lg px-2.5 py-1 text-xs font-semibold tabular-nums"
                      style={{
                        backgroundColor: palette.tintHex,
                        color: palette.primaryHex,
                      }}
                    >
                      {mAlokasi}
                    </span>
                  </div>

                  {/* Pertanyaan Pemantik */}
                  {pemantikList.length > 0 && (
                    <div>
                      <p className="text-xs font-bold uppercase tracking-wide text-slate-700">
                        Pertanyaan Pemantik:
                      </p>
                      <ol className="mt-1 list-decimal space-y-1 pl-5 text-sm text-slate-800">
                        {pemantikList.map((q, qIdx) => (
                          <li key={qIdx}>{q}</li>
                        ))}
                      </ol>
                    </div>
                  )}

                  {/* Tabel 3 Kolom Langkah Pembelajaran */}
                  <div className="overflow-x-auto">
                    <table
                      className="w-full border-collapse border bg-white text-xs sm:text-sm"
                      style={{ borderColor: palette.borderHex }}
                    >
                      <thead
                        style={{
                          backgroundColor: palette.primaryHex,
                          color: '#FFFFFF',
                        }}
                      >
                        <tr>
                          <th
                            className="w-1/5 border px-3 py-2 text-left font-semibold"
                            style={{ borderColor: palette.borderHex }}
                          >
                            Tahap &amp; Menit
                          </th>
                          <th
                            className="w-2/5 border px-3 py-2 text-left font-semibold"
                            style={{ borderColor: palette.borderHex }}
                          >
                            Aktivitas Pembelajaran Resmi
                          </th>
                          <th
                            className="w-2/5 border px-3 py-2 text-left font-semibold"
                            style={{ borderColor: palette.borderHex }}
                          >
                            Skrip Aksi Guru
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {[
                          {
                            title: 'Pembukaan',
                            durasi: lp?.pembukaan?.durasi_menit,
                            prinsip: safeCleanText(lp?.pembukaan?.prinsip_belajar, ''),
                            aktivitas: toStringList(lp?.pembukaan?.aktivitas_resmi),
                            skrip: toStringList(lp?.pembukaan?.skrip_aksi_guru),
                          },
                          {
                            title: 'Inti: Memahami',
                            durasi: lp?.inti_memahami?.durasi_menit,
                            prinsip: safeCleanText(lp?.inti_memahami?.prinsip_belajar, ''),
                            aktivitas: toStringList(lp?.inti_memahami?.aktivitas_resmi),
                            skrip: toStringList(lp?.inti_memahami?.skrip_aksi_guru),
                          },
                          {
                            title: 'Inti: Mengaplikasi',
                            durasi: lp?.inti_mengaplikasi?.durasi_menit,
                            prinsip: safeCleanText(lp?.inti_mengaplikasi?.prinsip_belajar, ''),
                            aktivitas: toStringList(lp?.inti_mengaplikasi?.aktivitas_resmi),
                            skrip: toStringList(lp?.inti_mengaplikasi?.skrip_aksi_guru),
                          },
                          {
                            title: 'Penutup: Merefleksi',
                            durasi: lp?.penutup_merefleksi?.durasi_menit,
                            prinsip: '',
                            aktivitas: toStringList(lp?.penutup_merefleksi?.aktivitas_resmi),
                            skrip: toStringList(
                              lp?.penutup_merefleksi?.pertanyaan_refleksi_murid,
                            ),
                          },
                        ].map((row) => (
                          <tr key={row.title} className="align-top">
                            <td className="border border-slate-200 px-3 py-2.5 font-semibold text-slate-900">
                              <div>{row.title}</div>
                              <div className="mt-0.5 text-xs font-normal tabular-nums text-slate-500">
                                {toDisplayText(row.durasi, '0')} menit
                              </div>
                              {row.prinsip && row.prinsip !== '-' && (
                                <div
                                  className="mt-1 text-[11px] font-medium"
                                  style={{ color: palette.primaryHex }}
                                >
                                  Prinsip: {row.prinsip}
                                </div>
                              )}
                            </td>
                            <td className="border border-slate-200 px-3 py-2.5 text-slate-800">
                              {row.aktivitas.length > 0 ? (
                                <ul className="list-disc space-y-1 pl-4">
                                  {row.aktivitas.map((a, i) => (
                                    <li key={i}>{a}</li>
                                  ))}
                                </ul>
                              ) : (
                                <span>-</span>
                              )}
                            </td>
                            <td className="border border-slate-200 px-3 py-2.5 text-slate-700">
                              {row.skrip.length > 0 ? (
                                <ul className="list-disc space-y-1 pl-4">
                                  {row.skrip.map((s, i) => (
                                    <li key={i}>{s}</li>
                                  ))}
                                </ul>
                              ) : (
                                <span>-</span>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  {/* Tabel 2 Kolom Diferensiasi */}
                  <div>
                    <p className="mb-1.5 text-xs font-bold uppercase tracking-wide text-slate-700">
                      Diferensiasi Pembelajaran Pertemuan {mNum}:
                    </p>
                    <div className="overflow-x-auto">
                      <table
                        className="w-full border-collapse border bg-white text-xs sm:text-sm"
                        style={{ borderColor: palette.borderHex }}
                      >
                        <tbody>
                          {[
                            [
                              'Pendampingan (Scaffolding)',
                              safeCleanText(perangkat?.diferensiasi_pembelajaran?.pendampingan),
                            ],
                            [
                              'Reguler (Sesuai Target)',
                              safeCleanText(perangkat?.diferensiasi_pembelajaran?.reguler),
                            ],
                            [
                              'Pengayaan (Tantangan HOTS)',
                              safeCleanText(perangkat?.diferensiasi_pembelajaran?.pengayaan),
                            ],
                          ].map(([label, desc]) => (
                            <tr
                              key={label}
                              className="border-b"
                              style={{ borderColor: palette.borderHex }}
                            >
                              <th
                                className="w-1/3 border-r px-3 py-2 text-left font-semibold text-slate-900"
                                style={{
                                  backgroundColor: palette.tintHex,
                                  borderColor: palette.borderHex,
                                }}
                              >
                                {label}
                              </th>
                              <td className="px-3 py-2 text-slate-800">{desc}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Tabel 4 Kolom Ceklis Observasi Cepat */}
                  {ceklisRows.length > 0 && (
                    <div>
                      <p className="mb-1.5 text-xs font-bold uppercase tracking-wide text-slate-700">
                        Ceklis Observasi Cepat Pertemuan {mNum}:
                      </p>
                      <div className="overflow-x-auto">
                        <table
                          className="w-full border-collapse border bg-white text-xs sm:text-sm"
                          style={{ borderColor: palette.borderHex }}
                        >
                          <thead
                            style={{
                              backgroundColor: palette.primaryHex,
                              color: '#FFFFFF',
                            }}
                          >
                            <tr>
                              <th
                                className="border px-3 py-2 text-left font-semibold"
                                style={{ borderColor: palette.borderHex }}
                              >
                                Indikator
                              </th>
                              <th
                                className="border px-3 py-2 text-left font-semibold"
                                style={{ borderColor: palette.borderHex }}
                              >
                                Mulai Berkembang
                              </th>
                              <th
                                className="border px-3 py-2 text-left font-semibold"
                                style={{ borderColor: palette.borderHex }}
                              >
                                Cakap
                              </th>
                              <th
                                className="border px-3 py-2 text-left font-semibold"
                                style={{ borderColor: palette.borderHex }}
                              >
                                Mahir
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {ceklisRows.map((row, cIdx) => (
                              <tr key={cIdx} className="align-top">
                                <td className="border border-slate-200 px-3 py-2 font-semibold text-slate-900">
                                  {safeCleanText(row?.indikator)}
                                </td>
                                <td className="border border-slate-200 px-3 py-2 text-slate-700">
                                  {safeCleanText(row?.mulai_berkembang)}
                                </td>
                                <td className="border border-slate-200 px-3 py-2 text-slate-700">
                                  {safeCleanText(row?.cakap)}
                                </td>
                                <td className="border border-slate-200 px-3 py-2 text-slate-700">
                                  {safeCleanText(row?.mahir)}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  {/* Antisipasi Miskonsepsi & Plan B Darurat */}
                  <div className="grid grid-cols-1 gap-3 pt-1 md:grid-cols-2">
                    <div
                      data-testid={`formal-miskonsepsi-${mNum}`}
                      className="rounded-lg border border-amber-200 bg-amber-50/60 p-3.5 text-xs sm:text-sm"
                    >
                      <p className="font-bold text-amber-950">
                        Antisipasi Miskonsepsi Murid:
                      </p>
                      {miskonsepsiList.length > 0 ? (
                        <ul className="mt-1.5 list-disc space-y-1 pl-4 text-slate-800">
                          {miskonsepsiList.map((item, mIdx) => (
                            <li key={mIdx}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p className="mt-1.5 text-slate-700">
                          Guru memantau pemahaman konsep inti murid dan segera meluruskan kekeliruan yang muncul saat diskusi kelas.
                        </p>
                      )}
                    </div>

                    <div
                      className="rounded-lg border p-3.5 text-xs sm:text-sm"
                      style={{
                        backgroundColor: palette.tintHex,
                        borderColor: palette.borderHex,
                      }}
                    >
                      <p className="font-bold" style={{ color: palette.primaryHex }}>
                        Skenario Cadangan (Plan B Darurat):
                      </p>
                      <p className="mt-1.5 leading-relaxed text-slate-800">
                        {safeCleanText(perangkat?.plan_b_darurat)}
                      </p>
                    </div>
                  </div>
                </div>
              );
            })}
          </section>

          {/* =============================================================== */}
          {/* BAGIAN IV. ASESMEN PEMBELAJARAN (1 BAB)                         */}
          {/* =============================================================== */}
          <section data-testid="formal-bagian-iv" className="space-y-4">
            <div
              className="rounded-lg px-4 py-2 text-sm font-bold tracking-wide text-white"
              style={{ backgroundColor: palette.primaryHex, color: '#FFFFFF' }}
            >
              BAGIAN IV. ASESMEN PEMBELAJARAN (1 BAB)
            </div>

            <div className="space-y-4 text-sm leading-relaxed text-slate-800">
              {/* 1. Diagnostik */}
              <div>
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  1. Asesmen Diagnostik (Awal Bab)
                </h4>
                {diagnostikList.length > 0 ? (
                  <ul className="mt-1 list-disc space-y-1 pl-5">
                    {diagnostikList.map((item, idx) => (
                      <li key={idx}>{item}</li>
                    ))}
                  </ul>
                ) : (
                  <p className="mt-1 pl-4 text-slate-600">-</p>
                )}
              </div>

              {/* 2. Formatif */}
              <div>
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  2. Asesmen Formatif (Selama Proses)
                </h4>
                {formatifList.length > 0 ? (
                  <ul className="mt-1 list-disc space-y-1 pl-5">
                    {formatifList.map((item, idx) => (
                      <li key={idx}>{item}</li>
                    ))}
                  </ul>
                ) : (
                  <p className="mt-1 pl-4 text-slate-600">-</p>
                )}
              </div>

              {/* 3. Sumatif Non-Tes */}
              <div>
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  3. Asesmen Sumatif Non-Tes
                </h4>
                <ul className="mt-1 list-disc space-y-1 pl-5">
                  <li>
                    <strong className="font-semibold text-slate-900">Produk / Proyek: </strong>
                    {safeCleanText(asesmenBab?.sumatif_non_tes?.produk_atau_proyek)}
                  </li>
                  <li>
                    <strong className="font-semibold text-slate-900">Praktik / Kinerja: </strong>
                    {safeCleanText(asesmenBab?.sumatif_non_tes?.praktik_atau_kinerja)}
                  </li>
                </ul>
              </div>

              {/* 4. Instrumen Soal Pilihan Ganda */}
              <div>
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  4. Instrumen Asesmen Sumatif — Soal Pilihan Ganda
                </h4>
                {soalPg.length > 0 ? (
                  <ol className="mt-2 list-decimal space-y-3 pl-5">
                    {soalPg.map((soal, idx) => {
                      const opsi = soal?.opsi ?? {};
                      const optionKeys = ['A', 'B', 'C', 'D'] as const;
                      return (
                        <li key={idx}>
                          <p className="font-medium text-slate-900">
                            {cleanItem(soal?.pertanyaan) || '-'}
                          </p>
                          <div className="mt-1 grid grid-cols-1 gap-1 pl-2 text-xs text-slate-700 sm:grid-cols-2 sm:text-sm">
                            {optionKeys.map((k) => {
                              const val = opsi[k];
                              if (!val) return null;
                              return (
                                <p key={k}>
                                  <strong className="font-semibold text-slate-900">{k}.</strong>{' '}
                                  {cleanItem(val)}
                                </p>
                              );
                            })}
                          </div>
                        </li>
                      );
                    })}
                  </ol>
                ) : (
                  <p className="mt-1 pl-4 text-slate-600">-</p>
                )}
              </div>

              {/* 5. Instrumen Soal Uraian */}
              <div>
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  5. Instrumen Asesmen Sumatif — Soal Uraian
                </h4>
                {soalUraian.length > 0 ? (
                  <ol className="mt-2 list-decimal space-y-2 pl-5">
                    {soalUraian.map((soal, idx) => (
                      <li key={idx}>{cleanItem(soal?.pertanyaan) || '-'}</li>
                    ))}
                  </ol>
                ) : (
                  <p className="mt-1 pl-4 text-slate-600">-</p>
                )}
              </div>

              {/* 6. Kunci Jawaban & Pedoman Penskoran */}
              <div
                className="rounded-xl border p-4"
                style={{
                  backgroundColor: palette.tintHex,
                  borderColor: palette.borderHex,
                }}
              >
                <h4 className="font-bold" style={{ color: palette.primaryHex }}>
                  6. Kunci Jawaban &amp; Pedoman Penskoran
                </h4>
                {soalPg.length > 0 && (
                  <div className="mt-2">
                    <p className="text-xs font-bold uppercase tracking-wide text-slate-700">
                      Kunci Pilihan Ganda:
                    </p>
                    <ol className="mt-1 list-decimal space-y-1 pl-5 text-xs sm:text-sm">
                      {soalPg.map((soal, idx) => (
                        <li key={idx}>
                          <strong
                            className="font-bold"
                            style={{ color: palette.primaryHex }}
                          >
                            {safeCleanText(soal?.kunci)}
                          </strong>
                          {soal?.pembahasan && (
                            <span className="text-slate-700">
                              {' '}
                              — {cleanItem(soal.pembahasan)}
                            </span>
                          )}
                        </li>
                      ))}
                    </ol>
                  </div>
                )}

                {soalUraian.length > 0 && (
                  <div className="mt-3">
                    <p className="text-xs font-bold uppercase tracking-wide text-slate-700">
                      Pedoman Penskoran Uraian:
                    </p>
                    <ol className="mt-1 list-decimal space-y-1 pl-5 text-xs sm:text-sm">
                      {soalUraian.map((soal, idx) => (
                        <li key={idx}>{cleanItem(soal?.pedoman_penskoran) || '-'}</li>
                      ))}
                    </ol>
                  </div>
                )}

                {soalPg.length === 0 && soalUraian.length === 0 && (
                  <p className="mt-1 text-slate-600">-</p>
                )}
              </div>
            </div>
          </section>

          {/* =============================================================== */}
          {/* 1 BLOK TANDA TANGAN TUNGGAL (BORDERLESS 2 KOLOM) — NON-ANONIM   */}
          {/* =============================================================== */}
          {!isAnonymous && (
            <div
              data-testid="single-signature-block"
              className="print-avoid-break grid grid-cols-1 gap-8 pt-6 text-sm text-slate-800 sm:grid-cols-2"
            >
              <div>
                <p>Mengetahui,</p>
                <p>Kepala Sekolah,</p>
                <div className="h-16" aria-hidden="true" />
                <p className="font-bold text-slate-900 underline underline-offset-4">
                  {safeCleanText(id?.principal_name)}
                </p>
                <p className="mt-0.5 text-xs tabular-nums text-slate-600">{principalNip}</p>
              </div>
              <div>
                <p>{tanggalDibuat}</p>
                <p>Guru Mata Pelajaran,</p>
                <div className="h-16" aria-hidden="true" />
                <p className="font-bold text-slate-900 underline underline-offset-4">
                  {safeCleanText(id?.full_name)}
                </p>
                <p className="mt-0.5 text-xs tabular-nums text-slate-600">{teacherNip}</p>
              </div>
            </div>
          )}

          {/* =============================================================== */}
          {/* LAMPIRAN: LEMBAR KERJA MURID (LKM) PERTEMUAN 1..N               */}
          {/* =============================================================== */}
          {meetings.map((meeting, idx) => {
            const mNum = meeting.metadata_sesi?.pertemuan_ke ?? idx + 1;
            const lkm = meeting.perangkat?.lembar_kerja_murid;
            const petunjukList = toStringList(lkm?.petunjuk_singkat);
            const tugasList = extractLkmTasks(lkm);

            return (
              <section
                key={`lampiran-lkm-${mNum}`}
                data-testid={`lampiran-lkm-block-${mNum}`}
                className="print-page-break border-t-2 border-dashed border-slate-300 pt-8"
              >
                <div className="text-center">
                  <h4
                    className="print-doc-title text-base font-bold sm:text-lg"
                    style={{ color: palette.primaryHex }}
                  >
                    LAMPIRAN: LEMBAR KERJA MURID (LKM) PERTEMUAN KE-{mNum}
                  </h4>
                  <p className="mt-1 text-sm font-semibold text-slate-900">
                    {safeCleanText(lkm?.judul_lkm, `LKM Pertemuan ${mNum}`)}
                  </p>
                </div>

                <div
                  className="mt-4 grid grid-cols-1 gap-2 rounded-xl border p-3.5 text-xs sm:grid-cols-2"
                  style={{
                    backgroundColor: palette.tintHex,
                    borderColor: palette.borderHex,
                  }}
                >
                  <div>
                    <span className="font-semibold text-slate-700">Nama Murid / Kelompok:</span>{' '}
                    ........................................
                  </div>
                  <div>
                    {isAnonymous ? (
                      <>
                        <span className="font-semibold text-slate-700">Kelas:</span>{' '}
                        ........................................
                      </>
                    ) : (
                      <>
                        <span className="font-semibold text-slate-700">Kelas / Rombel:</span>{' '}
                        {safeCleanText(meeting.metadata_sesi?.kelas || kelas)}
                      </>
                    )}
                  </div>
                </div>

                <div className="mt-4 space-y-4 text-sm text-slate-800">
                  <div>
                    <p className="text-xs font-bold uppercase tracking-wide text-slate-700">
                      Petunjuk Singkat:
                    </p>
                    {petunjukList.length > 0 ? (
                      <ol className="mt-1 list-decimal space-y-1 pl-5">
                        {petunjukList.map((p, pIdx) => (
                          <li key={pIdx}>{p}</li>
                        ))}
                      </ol>
                    ) : (
                      <p className="mt-1 text-slate-600">-</p>
                    )}
                  </div>

                  <div
                    className="rounded-xl border p-4"
                    style={{
                      backgroundColor: palette.tintHex,
                      borderColor: palette.borderHex,
                    }}
                  >
                    <p
                      className="text-xs font-bold uppercase tracking-wide"
                      style={{ color: palette.primaryHex }}
                    >
                      Studi Kasus Kontekstual
                    </p>
                    <p className="mt-1.5 leading-relaxed text-slate-800">
                      {safeCleanText(lkm?.studi_kasus_kontekstual)}
                    </p>
                  </div>

                  <div>
                    <p className="text-xs font-bold uppercase tracking-wide text-slate-700">
                      Tugas dan Pertanyaan untuk Murid:
                    </p>
                    {tugasList.length > 0 ? (
                      <ol className="mt-1.5 list-decimal space-y-3 pl-5">
                        {tugasList.map((t, tIdx) => (
                          <li key={tIdx}>
                            <p>{t}</p>
                            <div className="mt-2 h-8 border-b border-dotted border-slate-300" />
                          </li>
                        ))}
                      </ol>
                    ) : (
                      <p className="mt-1 text-slate-600">-</p>
                    )}
                  </div>
                </div>

                <p
                  data-testid={`lampiran-lkm-footer-${mNum}`}
                  className="mt-6 border-t border-slate-200 pt-3 text-center text-[11px] italic text-slate-500"
                >
                  {isAnonymous
                    ? `${safeCleanText(id?.subject_area)} • ${babTitle} • Tahun Ajaran ${tahunAjaran} / Semester ${semester}`
                    : `Disusun oleh ${safeCleanText(id?.full_name)} · ${safeCleanText(id?.school_name)} · Tahun Ajaran ${tahunAjaran} / Semester ${semester}`}
                </p>
              </section>
            );
          })}
        </article>
      )}

      {/* ================================================================= */}
      {/* SUB-TAB 2: PANDUAN MENGAJAR (RUN-SHEET)                           */}
      {/* ================================================================= */}
      {subTab === 'runsheet' && (
        <div
          data-testid="runsheet-panel"
          className="glass-panel space-y-5 rounded-2xl p-5 sm:p-6"
        >
          {/* Meeting Selector Buttons */}
          <div
            role="tablist"
            aria-label="Pilih pertemuan pada panduan mengajar"
            className="flex flex-wrap items-center gap-2 border-b border-slate-200/80 pb-4"
          >
            {meetings.map((item, idx) => {
              const num = item.metadata_sesi?.pertemuan_ke ?? idx + 1;
              const jp = extractMeetingJp(item);
              const active = idx === safeRunSheetIndex;
              return (
                <button
                  key={`runsheet-meeting-btn-${idx}`}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setRunSheetIndex(idx)}
                  className={`rounded-xl px-4 py-2 text-xs font-semibold tabular-nums transition-colors whitespace-nowrap sm:text-sm ${
                    active
                      ? 'bg-indigo-900 text-white shadow-xs'
                      : 'border border-slate-200 bg-white/90 text-slate-700 hover:border-indigo-300 hover:text-indigo-900'
                  }`}
                >
                  Pertemuan {num}
                  {jp !== null ? ` (${jp} JP)` : ''}
                </button>
              );
            })}
          </div>

          {/* Active Meeting Header */}
          <div className="flex flex-col gap-3 border-b border-slate-200/80 pb-4 sm:flex-row sm:items-start sm:justify-between">
            <div>
              <p className="text-xs font-semibold text-emerald-700">
                Panduan Praktis Guru · Pertemuan {activeRunNum} dari {activeRunTotal}
              </p>
              <h3 className="mt-1 text-lg font-bold text-slate-900">
                {safeCleanText(
                  activeRunPerangkat?.subtopik_pertemuan ||
                    rencanaPertemuan[safeRunSheetIndex]?.topik_pertemuan ||
                    activeRunMeta?.bab,
                  'Run-Sheet Pembelajaran',
                )}
              </h3>
              {activeRunPerangkat?.ringkasan_materi_pertemuan && (
                <p className="mt-1 text-sm leading-relaxed text-slate-600">
                  {safeCleanText(activeRunPerangkat.ringkasan_materi_pertemuan)}
                </p>
              )}
            </div>

            <div
              data-testid="runsheet-alokasi-waktu"
              className="inline-flex shrink-0 items-center gap-1.5 rounded-xl border border-indigo-200 bg-indigo-50/85 px-3.5 py-2 text-xs font-semibold tabular-nums text-indigo-950"
            >
              <Clock className="h-3.5 w-3.5 text-emerald-700" aria-hidden="true" />
              <span>Alokasi Waktu: {safeCleanText(activeRunMeta?.alokasi_waktu)}</span>
            </div>
          </div>

          {/* Card 1: Pertanyaan Pemantik */}
          <div className="rounded-xl border border-indigo-200/80 bg-indigo-50/55 p-4">
            <div className="flex items-center gap-2 text-sm font-bold text-indigo-950">
              <HelpCircle className="h-4 w-4 text-indigo-700" aria-hidden="true" />
              <span>Pertanyaan Pemantik di Kelas</span>
            </div>
            {activeRunPemantik.length > 0 ? (
              <ol className="mt-2 list-decimal space-y-1.5 pl-5 text-xs leading-relaxed text-slate-800 sm:text-sm">
                {activeRunPemantik.map((q, idx) => (
                  <li key={idx}>{q}</li>
                ))}
              </ol>
            ) : (
              <p className="mt-2 text-xs text-slate-600">
                Ajukan pertanyaan kontekstual pembuka sesuai subtopik pertemuan ini untuk memantik rasa ingin tahu murid.
              </p>
            )}
          </div>

          {/* Card 2: Alur Menit + Skrip Aksi Guru (4 Tahap) */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
            {[
              {
                label: '1. Pembukaan',
                menit: activeRunLp?.pembukaan?.durasi_menit ?? 0,
                prinsip: safeCleanText(activeRunLp?.pembukaan?.prinsip_belajar, ''),
                scripts: toStringList(activeRunLp?.pembukaan?.skrip_aksi_guru),
              },
              {
                label: '2. Inti — Memahami',
                menit: activeRunLp?.inti_memahami?.durasi_menit ?? 0,
                prinsip: safeCleanText(activeRunLp?.inti_memahami?.prinsip_belajar, ''),
                scripts: toStringList(activeRunLp?.inti_memahami?.skrip_aksi_guru),
              },
              {
                label: '3. Inti — Mengaplikasi',
                menit: activeRunLp?.inti_mengaplikasi?.durasi_menit ?? 0,
                prinsip: safeCleanText(activeRunLp?.inti_mengaplikasi?.prinsip_belajar, ''),
                scripts: toStringList(activeRunLp?.inti_mengaplikasi?.skrip_aksi_guru),
              },
              {
                label: '4. Penutup — Refleksi Murid',
                menit: activeRunLp?.penutup_merefleksi?.durasi_menit ?? 0,
                prinsip: '',
                scripts: toStringList(
                  activeRunLp?.penutup_merefleksi?.pertanyaan_refleksi_murid,
                ),
              },
            ].map((stage) => (
              <div
                key={stage.label}
                className="rounded-xl border border-slate-200/90 bg-white/95 p-4"
              >
                <div className="flex items-center justify-between gap-2">
                  <h4 className="text-sm font-bold text-indigo-900">{stage.label}</h4>
                  <span className="text-xs font-semibold tabular-nums text-emerald-700">
                    {toDisplayText(stage.menit, '0')} menit
                  </span>
                </div>
                {stage.prinsip && stage.prinsip !== '-' && (
                  <p className="mt-0.5 text-[11px] font-semibold text-indigo-700">
                    Prinsip: {stage.prinsip}
                  </p>
                )}
                <ul className="mt-2.5 list-disc space-y-1.5 pl-4 text-xs leading-relaxed text-slate-700 sm:text-sm">
                  {stage.scripts.length > 0 ? (
                    stage.scripts.map((s, idx) => <li key={idx}>{s}</li>)
                  ) : (
                    <li>Ikuti alur aktivitas pada dokumen RPPM resmi.</li>
                  )}
                </ul>
              </div>
            ))}
          </div>

          {/* Card 3: Diferensiasi 3 Tingkat */}
          <div className="space-y-2.5">
            <h4 className="text-sm font-bold text-slate-900">
              Diferensiasi Pembelajaran (3 Tingkat Kesiapan Murid)
            </h4>
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {[
                {
                  title: 'Pendampingan (Scaffolding)',
                  tone: 'border-amber-200 bg-amber-50/70 text-amber-950',
                  body: safeCleanText(
                    activeRunPerangkat?.diferensiasi_pembelajaran?.pendampingan,
                  ),
                },
                {
                  title: 'Reguler (Sesuai Target)',
                  tone: 'border-indigo-200 bg-indigo-50/60 text-indigo-950',
                  body: safeCleanText(
                    activeRunPerangkat?.diferensiasi_pembelajaran?.reguler,
                  ),
                },
                {
                  title: 'Pengayaan (Tantangan HOTS)',
                  tone: 'border-emerald-200 bg-emerald-50/70 text-emerald-950',
                  body: safeCleanText(
                    activeRunPerangkat?.diferensiasi_pembelajaran?.pengayaan,
                  ),
                },
              ].map((tier) => (
                <div key={tier.title} className={`rounded-xl border p-4 ${tier.tone}`}>
                  <p className="text-xs font-bold uppercase tracking-wide">{tier.title}</p>
                  <p className="mt-1.5 text-xs leading-relaxed text-slate-800 sm:text-sm">
                    {tier.body}
                  </p>
                </div>
              ))}
            </div>
          </div>

          {/* Card 4 & 5: Antisipasi Miskonsepsi (Full List) & Plan B Darurat */}
          <div className="grid grid-cols-1 gap-4 border-t border-slate-200/80 pt-4 md:grid-cols-2">
            <div
              data-testid="runsheet-miskonsepsi-card"
              className="rounded-xl border border-amber-200 bg-amber-50/75 p-4"
            >
              <div className="flex items-center gap-2 text-sm font-bold text-amber-950">
                <ShieldAlert className="h-4 w-4 text-amber-700" aria-hidden="true" />
                <span>Antisipasi Miskonsepsi Murid</span>
              </div>
              {activeRunMiskonsepsi.length > 0 ? (
                <ul className="mt-2 list-disc space-y-2 pl-4 text-xs leading-relaxed text-amber-950 sm:text-sm">
                  {activeRunMiskonsepsi.map((item, idx) => (
                    <li key={idx}>
                      <span className={item.cara_meluruskan ? 'font-semibold' : undefined}>
                        {item.miskonsepsi}
                      </span>
                      {item.cara_meluruskan && (
                        <p className="mt-0.5 text-xs text-amber-900/90">
                          Cara meluruskan: {item.cara_meluruskan}
                        </p>
                      )}
                    </li>
                  ))}
                </ul>
              ) : (
                <p className="mt-2 text-xs leading-relaxed text-amber-950 sm:text-sm">
                  Guru memantau pemahaman konsep inti murid selama diskusi kelompok dan segera meluruskan kekeliruan melalui contoh konkret.
                </p>
              )}
            </div>

            <div className="rounded-xl border border-indigo-200 bg-indigo-50/65 p-4">
              <h4 className="text-sm font-bold text-indigo-950">
                Skenario Cadangan (Plan B Darurat)
              </h4>
              <p className="mt-2 text-xs leading-relaxed text-slate-800 sm:text-sm">
                {safeCleanText(activeRunPerangkat?.plan_b_darurat)}
              </p>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
