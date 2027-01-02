import * as XLSX from 'xlsx';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  VerticalAlign,
  WidthType,
  type FileChild,
} from 'docx';
import type {
  GenerateAnnualPlanResponse,
  PromesRowItem,
  ProtaRowItem,
} from '../types';
import {
  GANJIL_MONTHS,
  GENAP_MONTHS,
  buildAnnualExcelFilename,
  buildAnnualWordFilename,
  cleanItem,
  computeAnnualTotals,
  formatNipDisplay,
  getPromesRowJp,
  getWeeksArray,
  safeNumber,
  stripLatexDollar,
  toStringList,
} from './helpers';

import {
  DOCX_CELL_MARGINS,
  DOCX_DEFAULT_STYLES,
  DOCX_FONT,
  DOCX_NO_BORDERS,
  DOCX_SIZE_BODY,
  DOCX_SIZE_TITLE,
  DOCX_SPACING,
  DOCX_TABLE_NO_BORDERS,
  DOCX_TEXT_BLACK,
  DOCX_TEXT_MUTED,
  getDocThemePalette,
  makeSpacerParagraph,
  makeThemedBorders,
  type DocThemeColor,
  type DocThemePalette,
} from './docxStyleConfig';

// A4 Landscape in twips (297mm x 210mm) & 1.5 cm margin (~850 twips)
const A4_LANDSCAPE_WIDTH_TWIPS = 16838;
const A4_LANDSCAPE_HEIGHT_TWIPS = 11906;
const MARGIN_15MM_TWIPS = 850;

function safeText(value: unknown, fallback = '-'): string {
  const cleaned = stripLatexDollar(value, '');
  return cleaned.length > 0 ? cleaned : fallback;
}

function splitProtaBySemester(rows: ProtaRowItem[]): {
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

function resolveMonths(raw: string[] | undefined, fallback: readonly string[]): string[] {
  if (Array.isArray(raw) && raw.length === 6) {
    return raw.map((m, idx) => stripLatexDollar(m, fallback[idx] ?? `Bulan ${idx + 1}`));
  }
  return [...fallback];
}

function triggerBrowserBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  anchor.style.display = 'none';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);
}

/* ============================================================================
 * 1. EXCEL EDITABLE (.xlsx) BUILDER — 4 SHEETS (SheetJS / xlsx)
 * ============================================================================ */

function isAnnualAnonymous(data: GenerateAnnualPlanResponse): boolean {
  return Boolean(data.identitas_terkunci?.is_anonymous);
}

function appendExcelSignatureBlock(
  rows: Array<Array<string | number>>,
  merges: XLSX.Range[],
  data: GenerateAnnualPlanResponse,
  leftStartCol: number,
  leftEndCol: number,
  rightStartCol: number,
  rightEndCol: number,
): void {
  if (isAnnualAnonymous(data)) return;
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);
  const principalNip = formatNipDisplay(id?.principal_nip_type, id?.principal_nip);
  const totalCols = Math.max(leftEndCol, rightEndCol) + 1;

  const makeBlankRow = (): Array<string | number> => Array(totalCols).fill('');
  const putPair = (leftVal: string, rightVal: string) => {
    const r = makeBlankRow();
    r[leftStartCol] = leftVal;
    r[rightStartCol] = rightVal;
    const rowIdx = rows.length;
    rows.push(r);
    if (leftEndCol > leftStartCol) {
      merges.push({ s: { r: rowIdx, c: leftStartCol }, e: { r: rowIdx, c: leftEndCol } });
    }
    if (rightEndCol > rightStartCol) {
      merges.push({ s: { r: rowIdx, c: rightStartCol }, e: { r: rowIdx, c: rightEndCol } });
    }
  };

  rows.push(makeBlankRow());
  putPair('Mengetahui,', safeText(meta?.tanggal_dibuat));
  putPair('Kepala Sekolah,', 'Guru Mata Pelajaran,');
  rows.push(makeBlankRow());
  rows.push(makeBlankRow());
  rows.push(makeBlankRow());
  putPair(safeText(id?.principal_name), safeText(id?.full_name));
  putPair(principalNip, teacherNip);
}

function buildAtpSheet(data: GenerateAnnualPlanResponse): XLSX.WorkSheet {
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const dok = data.dokumen;
  const totals = computeAnnualTotals(dok);
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);
  const atpRows = Array.isArray(dok?.pemetaan_atp) ? dok.pemetaan_atp : [];

  const rows: Array<Array<string | number>> = [];
  const merges: XLSX.Range[] = [];

  rows.push(['CAPAIAN PEMBELAJARAN, TUJUAN PEMBELAJARAN, DAN ALUR TUJUAN PEMBELAJARAN (CP-TP-ATP)']);
  merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } });
  rows.push([
    `MATA PELAJARAN: ${safeText(id?.subject_area).toUpperCase()} | ${safeText(meta?.kelas).toUpperCase()}`,
  ]);
  merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 8 } });
  rows.push([]);

  const isAnonymous = isAnnualAnonymous(data);
  const identityPairs: Array<[string, string]> = isAnonymous
    ? [
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Fase', safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`)],
        ['Tahun Ajaran', safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)],
        [
          'Alokasi JP / Minggu',
          `${safeNumber(meta?.jp_per_minggu, 4)} JP/minggu (Ganjil ${safeNumber(meta?.pekan_efektif_ganjil, 18)} pekan · Genap ${safeNumber(meta?.pekan_efektif_genap, 16)} pekan)`,
        ],
      ]
    : [
        ['Satuan Pendidikan', safeText(id?.school_name)],
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Fase', safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`)],
        ['Tahun Ajaran', safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)],
        ['Penyusun', `${safeText(id?.full_name)} (${teacherNip})`],
        [
          'Alokasi JP / Minggu',
          `${safeNumber(meta?.jp_per_minggu, 4)} JP/minggu (Ganjil ${safeNumber(meta?.pekan_efektif_ganjil, 18)} pekan · Genap ${safeNumber(meta?.pekan_efektif_genap, 16)} pekan)`,
        ],
      ];

  for (const [label, value] of identityPairs) {
    const rIdx = rows.length;
    rows.push([label, '', value]);
    merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: 1 } });
    merges.push({ s: { r: rIdx, c: 2 }, e: { r: rIdx, c: 8 } });
  }

  rows.push([]);

  // CP Semester Ganjil & Genap
  const cpGanjilRow = rows.length;
  rows.push(['Capaian Pembelajaran (CP) Semester Ganjil', '', safeText(dok?.cp_per_semester?.ganjil)]);
  merges.push({ s: { r: cpGanjilRow, c: 0 }, e: { r: cpGanjilRow, c: 1 } });
  merges.push({ s: { r: cpGanjilRow, c: 2 }, e: { r: cpGanjilRow, c: 8 } });

  const cpGenapRow = rows.length;
  rows.push(['Capaian Pembelajaran (CP) Semester Genap', '', safeText(dok?.cp_per_semester?.genap)]);
  merges.push({ s: { r: cpGenapRow, c: 0 }, e: { r: cpGenapRow, c: 1 } });
  merges.push({ s: { r: cpGenapRow, c: 2 }, e: { r: cpGenapRow, c: 8 } });

  rows.push([]);

  // Header Tabel ATP
  rows.push([
    'No',
    'Kode TP',
    'Semester',
    'Bab',
    'Elemen',
    'Tujuan Pembelajaran',
    'Materi Pokok',
    'JP',
    'Dimensi Profil Lulusan',
  ]);

  if (atpRows.length === 0) {
    rows.push([1, '-', '-', '-', '-', 'Belum ada data pemetaan ATP.', '-', 0, '-']);
  } else {
    atpRows.forEach((item, idx) => {
      const dimensi = toStringList(item?.dimensi_profil_lulusan).join(', ') || '-';
      rows.push([
        idx + 1,
        safeText(item?.kode_tp),
        safeText(item?.semester),
        safeText(item?.bab),
        safeText(item?.elemen),
        cleanItem(item?.tujuan_pembelajaran) || '-',
        safeText(item?.materi_pokok),
        safeNumber(item?.alokasi_jp, 0),
        dimensi,
      ]);
    });
  }

  const totalRowIdx = rows.length;
  rows.push(['TOTAL ALOKASI WAKTU (1 TAHUN AJARAN)', '', '', '', '', '', '', totals.atpTotalJp, '']);
  merges.push({ s: { r: totalRowIdx, c: 0 }, e: { r: totalRowIdx, c: 6 } });

  appendExcelSignatureBlock(rows, merges, data, 1, 3, 6, 8);

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 6 },
    { wch: 11 },
    { wch: 12 },
    { wch: 24 },
    { wch: 18 },
    { wch: 46 },
    { wch: 26 },
    { wch: 8 },
    { wch: 28 },
  ];
  return ws;
}

function buildProtaSheet(data: GenerateAnnualPlanResponse): XLSX.WorkSheet {
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const dok = data.dokumen;
  const totals = computeAnnualTotals(dok);
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);
  const protaRows = Array.isArray(dok?.prota) ? dok.prota : [];
  const { ganjil, genap } = splitProtaBySemester(protaRows);

  const rows: Array<Array<string | number>> = [];
  const merges: XLSX.Range[] = [];

  rows.push(['PROGRAM TAHUNAN (PROTA)']);
  merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } });
  rows.push([
    `MATA PELAJARAN: ${safeText(id?.subject_area).toUpperCase()} | ${safeText(meta?.kelas).toUpperCase()}`,
  ]);
  merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 6 } });
  rows.push([]);

  const isAnonymous = isAnnualAnonymous(data);
  const identityPairs: Array<[string, string]> = isAnonymous
    ? [
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Fase', safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`)],
        ['Tahun Ajaran', safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)],
        [
          'Alokasi JP / Minggu',
          `${safeNumber(meta?.jp_per_minggu, 4)} JP/minggu (Ganjil ${safeNumber(meta?.pekan_efektif_ganjil, 18)} pekan · Genap ${safeNumber(meta?.pekan_efektif_genap, 16)} pekan)`,
        ],
      ]
    : [
        ['Satuan Pendidikan', safeText(id?.school_name)],
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Fase', safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`)],
        ['Tahun Ajaran', safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)],
        ['Penyusun', `${safeText(id?.full_name)} (${teacherNip})`],
      ];
  for (const [label, value] of identityPairs) {
    const rIdx = rows.length;
    rows.push([label, '', value]);
    merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: 1 } });
    merges.push({ s: { r: rIdx, c: 2 }, e: { r: rIdx, c: 6 } });
  }

  rows.push([]);
  rows.push([
    'No',
    'Semester',
    'Bab / Kegiatan',
    'Kode TP',
    'Ringkasan Materi',
    'Alokasi JP',
    'Keterangan',
  ]);

  let seq = 1;
  ganjil.forEach((item) => {
    rows.push([
      seq++,
      'Ganjil',
      safeText(item?.bab),
      safeText(item?.kode_tp_terkait),
      safeText(item?.ringkasan_materi),
      safeNumber(item?.alokasi_jp, 0),
      safeText(item?.keterangan),
    ]);
  });

  const subGanjilRow = rows.length;
  rows.push(['Subtotal Alokasi Waktu Semester Ganjil', '', '', '', '', totals.protaGanjilJp, '']);
  merges.push({ s: { r: subGanjilRow, c: 0 }, e: { r: subGanjilRow, c: 4 } });

  genap.forEach((item) => {
    rows.push([
      seq++,
      'Genap',
      safeText(item?.bab),
      safeText(item?.kode_tp_terkait),
      safeText(item?.ringkasan_materi),
      safeNumber(item?.alokasi_jp, 0),
      safeText(item?.keterangan),
    ]);
  });

  const subGenapRow = rows.length;
  rows.push(['Subtotal Alokasi Waktu Semester Genap', '', '', '', '', totals.protaGenapJp, '']);
  merges.push({ s: { r: subGenapRow, c: 0 }, e: { r: subGenapRow, c: 4 } });

  const totalRow = rows.length;
  rows.push(['TOTAL ALOKASI WAKTU 1 TAHUN AJARAN', '', '', '', '', totals.protaTotalJp, '']);
  merges.push({ s: { r: totalRow, c: 0 }, e: { r: totalRow, c: 4 } });

  appendExcelSignatureBlock(rows, merges, data, 1, 2, 4, 6);

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 6 },
    { wch: 12 },
    { wch: 28 },
    { wch: 14 },
    { wch: 42 },
    { wch: 12 },
    { wch: 26 },
  ];
  return ws;
}

function buildPromesSheet(
  data: GenerateAnnualPlanResponse,
  semester: 'Ganjil' | 'Genap',
): XLSX.WorkSheet {
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const dok = data.dokumen;
  const totals = computeAnnualTotals(dok);
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);

  const isGanjil = semester === 'Ganjil';
  const block = isGanjil ? dok?.promes_ganjil : dok?.promes_genap;
  const months = resolveMonths(block?.bulan, isGanjil ? GANJIL_MONTHS : GENAP_MONTHS);
  const baris: PromesRowItem[] = Array.isArray(block?.baris) ? block.baris : [];
  const totalJp = isGanjil ? totals.promesGanjilTotalJp : totals.promesGenapTotalJp;
  const weekTotals = isGanjil ? totals.promesGanjilWeekTotals : totals.promesGenapWeekTotals;
  const pekanEfektif = isGanjil
    ? safeNumber(meta?.pekan_efektif_ganjil, 18)
    : safeNumber(meta?.pekan_efektif_genap, 16);
  const jpPerWeek = safeNumber(meta?.jp_per_minggu, 4);

  const rows: Array<Array<string | number>> = [];
  const merges: XLSX.Range[] = [];

  rows.push([`PROGRAM SEMESTER ${semester.toUpperCase()} (PROMES)`]);
  merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 27 } });
  rows.push([
    `MATA PELAJARAN: ${safeText(id?.subject_area).toUpperCase()} | ${safeText(meta?.kelas).toUpperCase()} | TAHUN AJARAN ${safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)}`,
  ]);
  merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 27 } });
  rows.push([]);

  const isAnonymous = isAnnualAnonymous(data);
  const infoPairs: Array<[string, string]> = isAnonymous
    ? [
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Semester', `${safeText(meta?.kelas)} / Semester ${semester}`],
        ['Tahun Ajaran', safeText(meta?.tahun_ajaran || data.app_settings?.academic_year)],
        [
          'Pekan Efektif',
          `${pekanEfektif} pekan × ${jpPerWeek} JP/minggu = ${pekanEfektif * jpPerWeek} JP`,
        ],
      ]
    : [
        ['Satuan Pendidikan', safeText(id?.school_name)],
        ['Mata Pelajaran', safeText(id?.subject_area)],
        ['Kelas / Semester', `${safeText(meta?.kelas)} / Semester ${semester}`],
        ['Penyusun', `${safeText(id?.full_name)} (${teacherNip})`],
        [
          'Pekan Efektif',
          `${pekanEfektif} pekan × ${jpPerWeek} JP/minggu = ${pekanEfektif * jpPerWeek} JP`,
        ],
      ];
  for (const [label, value] of infoPairs) {
    const rIdx = rows.length;
    rows.push([label, '', value]);
    merges.push({ s: { r: rIdx, c: 0 }, e: { r: rIdx, c: 1 } });
    merges.push({ s: { r: rIdx, c: 2 }, e: { r: rIdx, c: 27 } });
  }

  rows.push([]);

  // 2-row header: No | Bab/Kegiatan | Kode TP | JP | Bulan (merge 4 cols) x 6
  const headerTopIdx = rows.length;
  const headerTop: Array<string | number> = ['No', 'Bab / Kegiatan', 'Kode TP', 'JP'];
  months.forEach((m) => {
    headerTop.push(m, '', '', '');
  });
  rows.push(headerTop);

  const headerSubIdx = rows.length;
  const headerSub: Array<string | number> = ['', '', '', ''];
  months.forEach(() => {
    headerSub.push(1, 2, 3, 4);
  });
  rows.push(headerSub);

  // Vertical merges for columns 0..3 across the 2 header rows
  for (let c = 0; c <= 3; c++) {
    merges.push({ s: { r: headerTopIdx, c }, e: { r: headerSubIdx, c } });
  }
  // Horizontal merges for each month across 4 week columns
  months.forEach((_, mIdx) => {
    const startCol = 4 + mIdx * 4;
    merges.push({ s: { r: headerTopIdx, c: startCol }, e: { r: headerTopIdx, c: startCol + 3 } });
  });

  // Matrix data rows
  if (baris.length === 0) {
    const emptyRow: Array<string | number> = [
      1,
      `Belum ada data Promes Semester ${semester}.`,
      '-',
      0,
      ...Array(24).fill(''),
    ];
    rows.push(emptyRow);
  } else {
    baris.forEach((row, idx) => {
      const rowJp = getPromesRowJp(row, months);
      const cells: Array<string | number> = [
        idx + 1,
        safeText(row?.bab_atau_kegiatan),
        safeText(row?.kode_tp),
        rowJp,
      ];
      months.forEach((month) => {
        const weeks = getWeeksArray(row?.distribusi_bulan, month);
        for (let w = 0; w < 4; w++) {
          cells.push(weeks[w] > 0 ? weeks[w] : '');
        }
      });
      rows.push(cells);
    });
  }

  // Total JP row
  const totalRowIdx = rows.length;
  const totalCells: Array<string | number> = [
    `TOTAL ALOKASI WAKTU SEMESTER ${semester.toUpperCase()}`,
    '',
    '',
    totalJp,
    ...weekTotals.map((val) => (val > 0 ? val : '')),
  ];
  rows.push(totalCells);
  merges.push({ s: { r: totalRowIdx, c: 0 }, e: { r: totalRowIdx, c: 2 } });

  appendExcelSignatureBlock(rows, merges, data, 1, 6, 18, 26);

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 5 },
    { wch: 32 },
    { wch: 11 },
    { wch: 6 },
    ...Array.from({ length: 24 }, () => ({ wch: 4.5 })),
  ];
  return ws;
}

export function buildAnnualWorkbook(data: GenerateAnnualPlanResponse): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, buildAtpSheet(data), 'CP-TP-ATP');
  XLSX.utils.book_append_sheet(wb, buildProtaSheet(data), 'Prota');
  XLSX.utils.book_append_sheet(wb, buildPromesSheet(data, 'Ganjil'), 'Promes Ganjil');
  XLSX.utils.book_append_sheet(wb, buildPromesSheet(data, 'Genap'), 'Promes Genap');
  return wb;
}

export function downloadAnnualExcel(data: GenerateAnnualPlanResponse): string {
  const wb = buildAnnualWorkbook(data);
  const arrayBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const blob = new Blob([arrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const filename = buildAnnualExcelFilename(data);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

/* ============================================================================
 * 2. WORD RESMI (.docx) BUILDER — A4 LANDSCAPE (4 BAGIAN + 4 TANDA TANGAN)
 * ============================================================================ */

function bodyRun(
  text: string,
  options?: {
    bold?: boolean;
    italics?: boolean;
    underline?: boolean;
    size?: number;
    color?: string;
  },
): TextRun {
  return new TextRun({
    text,
    font: DOCX_FONT,
    size: options?.size ?? DOCX_SIZE_BODY,
    bold: options?.bold ?? false,
    italics: options?.italics ?? false,
    underline: options?.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: options?.color ?? DOCX_TEXT_BLACK,
  });
}

function makeCell(
  children: Paragraph[],
  theme: DocThemePalette,
  options?: {
    widthPct?: number;
    shading?: string;
    borderless?: boolean;
    columnSpan?: number;
    rowSpan?: number;
  },
): TableCell {
  return new TableCell({
    width:
      options?.widthPct !== undefined
        ? { size: options.widthPct, type: WidthType.PERCENTAGE }
        : undefined,
    columnSpan: options?.columnSpan,
    rowSpan: options?.rowSpan,
    verticalAlign: VerticalAlign.CENTER,
    shading: options?.shading
      ? { type: ShadingType.CLEAR, color: 'auto', fill: options.shading }
      : undefined,
    borders: options?.borderless ? DOCX_NO_BORDERS : makeThemedBorders(theme),
    margins: DOCX_CELL_MARGINS,
    children,
  });
}

function makeSectionHeader(
  title: string,
  subtitle: string,
  pageBreakBefore: boolean,
  theme: DocThemePalette,
): Paragraph[] {
  return [
    new Paragraph({
      pageBreakBefore,
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        bodyRun(title, {
          bold: true,
          size: DOCX_SIZE_TITLE,
          color: theme.primary,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      border: {
        bottom: { style: BorderStyle.DOUBLE, size: 8, color: theme.primary },
      },
      children: [
        bodyRun(subtitle, {
          bold: true,
          size: DOCX_SIZE_BODY,
          color: DOCX_TEXT_BLACK,
        }),
      ],
    }),
    makeSpacerParagraph(),
  ];
}

function makeCompactIdentityTable(
  data: GenerateAnnualPlanResponse,
  theme: DocThemePalette,
  extraRow?: [string, string],
): Table {
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const isAnonymous = isAnnualAnonymous(data);
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);

  const pairs: Array<[string, string, string, string]> = isAnonymous
    ? [
        [
          'Mata Pelajaran',
          safeText(id?.subject_area),
          'Tahun Ajaran',
          safeText(meta?.tahun_ajaran || data.app_settings?.academic_year),
        ],
        [
          'Kelas / Fase',
          safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`),
          extraRow ? extraRow[0] : 'Alokasi JP / Minggu',
          extraRow
            ? extraRow[1]
            : `${safeNumber(meta?.jp_per_minggu, 4)} JP/minggu (Ganjil ${safeNumber(meta?.pekan_efektif_ganjil, 18)} pekan · Genap ${safeNumber(meta?.pekan_efektif_genap, 16)} pekan)`,
        ],
      ]
    : [
        [
          'Satuan Pendidikan',
          safeText(id?.school_name),
          'Tahun Ajaran',
          safeText(meta?.tahun_ajaran || data.app_settings?.academic_year),
        ],
        [
          'Mata Pelajaran',
          safeText(id?.subject_area),
          'Kelas / Fase',
          safeText(meta?.kelas, `Kelas ${meta?.grade_level ?? 7} (Fase D)`),
        ],
        [
          'Penyusun',
          `${safeText(id?.full_name)} (${teacherNip})`,
          extraRow ? extraRow[0] : 'Alokasi JP / Minggu',
          extraRow
            ? extraRow[1]
            : `${safeNumber(meta?.jp_per_minggu, 4)} JP/minggu (Ganjil ${safeNumber(meta?.pekan_efektif_ganjil, 18)} pekan · Genap ${safeNumber(meta?.pekan_efektif_genap, 16)} pekan)`,
        ],
      ];

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: pairs.map(
      ([l1, v1, l2, v2]) =>
        new TableRow({
          children: [
            makeCell(
              [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(l1, { bold: true })] })],
              theme,
              { widthPct: 16, shading: theme.tint },
            ),
            makeCell(
              [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(v1)] })],
              theme,
              { widthPct: 34 },
            ),
            makeCell(
              [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(l2, { bold: true })] })],
              theme,
              { widthPct: 16, shading: theme.tint },
            ),
            makeCell(
              [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(v2)] })],
              theme,
              { widthPct: 34 },
            ),
          ],
        }),
    ),
  });
}

function makeBorderlessSignatureBlock(
  data: GenerateAnnualPlanResponse,
  theme: DocThemePalette,
): FileChild[] {
  if (isAnnualAnonymous(data)) return [];
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const teacherNip = formatNipDisplay(id?.nip_type, id?.nip);
  const principalNip = formatNipDisplay(id?.principal_nip_type, id?.principal_nip);

  return [
    makeSpacerParagraph(),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: DOCX_TABLE_NO_BORDERS,
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            makeCell(
              [
                new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('Mengetahui,')] }),
                new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('Kepala Sekolah,')] }),
                makeSpacerParagraph(),
                makeSpacerParagraph(),
                makeSpacerParagraph(),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun(safeText(id?.principal_name), {
                      bold: true,
                      underline: true,
                    }),
                  ],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(principalNip, { color: DOCX_TEXT_MUTED })],
                }),
              ],
              theme,
              { widthPct: 50, borderless: true },
            ),
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(safeText(meta?.tanggal_dibuat))],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun('Guru Mata Pelajaran,')],
                }),
                makeSpacerParagraph(),
                makeSpacerParagraph(),
                makeSpacerParagraph(),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun(safeText(id?.full_name), {
                      bold: true,
                      underline: true,
                    }),
                  ],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(teacherNip, { color: DOCX_TEXT_MUTED })],
                }),
              ],
              theme,
              { widthPct: 50, borderless: true },
            ),
          ],
        }),
      ],
    }),
  ];
}

function buildWordPromesMatrixTable(
  data: GenerateAnnualPlanResponse,
  semester: 'Ganjil' | 'Genap',
  theme: DocThemePalette,
): Table {
  const dok = data.dokumen;
  const totals = computeAnnualTotals(dok);
  const isGanjil = semester === 'Ganjil';
  const block = isGanjil ? dok?.promes_ganjil : dok?.promes_genap;
  const months = resolveMonths(block?.bulan, isGanjil ? GANJIL_MONTHS : GENAP_MONTHS);
  const baris: PromesRowItem[] = Array.isArray(block?.baris) ? block.baris : [];
  const totalJp = isGanjil ? totals.promesGanjilTotalJp : totals.promesGenapTotalJp;
  const weekTotals = isGanjil ? totals.promesGanjilWeekTotals : totals.promesGenapWeekTotals;

  const headerRow1 = new TableRow({
    tableHeader: true,
    children: [
      makeCell(
        [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('No', { bold: true, color: theme.textOnPrimary })],
          }),
        ],
        theme,
        { widthPct: 3, shading: theme.primary, rowSpan: 2 },
      ),
      makeCell(
        [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [
              bodyRun('Bab / Kegiatan Pembelajaran', {
                bold: true,
                color: theme.textOnPrimary,
              }),
            ],
          }),
        ],
        theme,
        { widthPct: 24, shading: theme.primary, rowSpan: 2 },
      ),
      makeCell(
        [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('Kode TP', { bold: true, color: theme.textOnPrimary })],
          }),
        ],
        theme,
        { widthPct: 7, shading: theme.primary, rowSpan: 2 },
      ),
      makeCell(
        [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('JP', { bold: true, color: theme.textOnPrimary })],
          }),
        ],
        theme,
        { widthPct: 4, shading: theme.primary, rowSpan: 2 },
      ),
      ...months.map((month) =>
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(month, { bold: true, color: theme.textOnPrimary })],
            }),
          ],
          theme,
          { widthPct: 10.33, shading: theme.primary, columnSpan: 4 },
        ),
      ),
    ],
  });

  const headerRow2 = new TableRow({
    tableHeader: true,
    children: months.flatMap(() =>
      [1, 2, 3, 4].map((weekNum) =>
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [
                bodyRun(String(weekNum), {
                  bold: true,
                  color: DOCX_TEXT_BLACK,
                }),
              ],
            }),
          ],
          theme,
          { widthPct: 2.58, shading: theme.tint },
        ),
      ),
    ),
  });

  const dataRows: TableRow[] =
    baris.length > 0
      ? baris.map((row, idx) => {
          const rowJp = getPromesRowJp(row, months);
          return new TableRow({
            children: [
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(String(idx + 1))],
                  }),
                ],
                theme,
              ),
              makeCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(safeText(row?.bab_atau_kegiatan))],
                  }),
                ],
                theme,
              ),
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(safeText(row?.kode_tp))],
                  }),
                ],
                theme,
              ),
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(String(rowJp), { bold: true })],
                  }),
                ],
                theme,
              ),
              ...months.flatMap((month) => {
                const weeks = getWeeksArray(row?.distribusi_bulan, month);
                return weeks.map((val) =>
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { ...DOCX_SPACING },
                        children: [
                          bodyRun(val > 0 ? String(val) : '', {
                            bold: val > 0,
                            color: val > 0 ? theme.primary : DOCX_TEXT_MUTED,
                          }),
                        ],
                      }),
                    ],
                    theme,
                    {
                      shading: val > 0 ? theme.tint : undefined,
                    },
                  ),
                );
              }),
            ],
          });
        })
      : [
          new TableRow({
            children: [
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [
                      bodyRun(`Belum ada data Promes Semester ${semester}.`, {
                        italics: true,
                      }),
                    ],
                  }),
                ],
                theme,
                { columnSpan: 28 },
              ),
            ],
          }),
        ];

  const totalRow = new TableRow({
    children: [
      makeCell(
        [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            spacing: { ...DOCX_SPACING },
            children: [
              bodyRun(`TOTAL JP SEMESTER ${semester.toUpperCase()}`, {
                bold: true,
                color: DOCX_TEXT_BLACK,
              }),
            ],
          }),
        ],
        theme,
        { columnSpan: 3, shading: theme.tint },
      ),
      makeCell(
        [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { ...DOCX_SPACING },
            children: [
              bodyRun(String(totalJp), {
                bold: true,
                color: theme.primary,
              }),
            ],
          }),
        ],
        theme,
        { shading: theme.tint },
      ),
      ...weekTotals.map((val) =>
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [
                bodyRun(val > 0 ? String(val) : '', {
                  bold: true,
                  color: DOCX_TEXT_BLACK,
                }),
              ],
            }),
          ],
          theme,
          { shading: theme.tint },
        ),
      ),
    ],
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow1, headerRow2, ...dataRows, totalRow],
  });
}

export function buildAnnualWordDocument(
  data: GenerateAnnualPlanResponse,
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  const id = data.identitas_terkunci;
  const meta = data.metadata_tahunan;
  const dok = data.dokumen;
  const totals = computeAnnualTotals(dok);

  const mapelUpper = safeText(id?.subject_area).toUpperCase();
  const kelasUpper = safeText(meta?.kelas, `KELAS ${meta?.grade_level ?? 7} (FASE D)`).toUpperCase();
  const taText = safeText(meta?.tahun_ajaran || data.app_settings?.academic_year);
  const subtitle = `MATA PELAJARAN: ${mapelUpper} | ${kelasUpper} | TAHUN AJARAN ${taText}`;

  const atpRows = Array.isArray(dok?.pemetaan_atp) ? dok.pemetaan_atp : [];
  const protaRows = Array.isArray(dok?.prota) ? dok.prota : [];
  const { ganjil: protaGanjil, genap: protaGenap } = splitProtaBySemester(protaRows);

  const children: FileChild[] = [];

  // =========================================================================
  // BAGIAN 1: CP, TP, DAN ATP
  // =========================================================================
  children.push(
    ...makeSectionHeader(
      'CAPAIAN PEMBELAJARAN, TUJUAN PEMBELAJARAN, DAN ALUR TUJUAN PEMBELAJARAN (CP–TP–ATP)',
      subtitle,
      false,
      theme,
    ),
    makeCompactIdentityTable(data, theme),
    makeSpacerParagraph(),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Capaian Pembelajaran (CP) Semester Ganjil:', {
                      bold: true,
                      color: theme.primary,
                    }),
                  ],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(safeText(dok?.cp_per_semester?.ganjil))],
                }),
              ],
              theme,
              { widthPct: 50, shading: theme.tint },
            ),
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Capaian Pembelajaran (CP) Semester Genap:', {
                      bold: true,
                      color: theme.primary,
                    }),
                  ],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(safeText(dok?.cp_per_semester?.genap))],
                }),
              ],
              theme,
              { widthPct: 50, shading: theme.tint },
            ),
          ],
        }),
      ],
    }),
    makeSpacerParagraph(),
  );

  // Tabel Pemetaan ATP (9 kolom)
  const atpHeaders: Array<[string, number]> = [
    ['No', 4],
    ['Kode TP', 7],
    ['Semester', 8],
    ['Bab', 14],
    ['Elemen', 11],
    ['Tujuan Pembelajaran', 26],
    ['Materi Pokok', 13],
    ['JP', 5],
    ['Dimensi Profil Lulusan', 12],
  ];

  const atpTableRows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      children: atpHeaders.map(([label, widthPct]) =>
        makeCell(
          [
            new Paragraph({
              alignment:
                label === 'No' || label === 'Kode TP' || label === 'JP'
                  ? AlignmentType.CENTER
                  : AlignmentType.LEFT,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(label, { bold: true, color: theme.textOnPrimary })],
            }),
          ],
          theme,
          { widthPct, shading: theme.primary },
        ),
      ),
    }),
    ...(atpRows.length > 0
      ? atpRows.map((item, idx) => {
          const dimensi = toStringList(item?.dimensi_profil_lulusan).join(', ') || '-';
          return new TableRow({
            children: [
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(String(idx + 1))],
                  }),
                ],
                theme,
                { widthPct: 4 },
              ),
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(safeText(item?.kode_tp), { bold: true })],
                  }),
                ],
                theme,
                { widthPct: 7 },
              ),
              makeCell(
                [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(safeText(item?.semester))] })],
                theme,
                { widthPct: 8 },
              ),
              makeCell(
                [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(safeText(item?.bab))] })],
                theme,
                { widthPct: 14 },
              ),
              makeCell(
                [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(safeText(item?.elemen))] })],
                theme,
                { widthPct: 11 },
              ),
              makeCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(cleanItem(item?.tujuan_pembelajaran) || '-')],
                  }),
                ],
                theme,
                { widthPct: 26 },
              ),
              makeCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(safeText(item?.materi_pokok))],
                  }),
                ],
                theme,
                { widthPct: 13 },
              ),
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [
                      bodyRun(String(safeNumber(item?.alokasi_jp, 0)), {
                        bold: true,
                      }),
                    ],
                  }),
                ],
                theme,
                { widthPct: 5 },
              ),
              makeCell(
                [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(dimensi)] })],
                theme,
                { widthPct: 12 },
              ),
            ],
          });
        })
      : [
          new TableRow({
            children: [
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun('Belum ada data pemetaan ATP.', { italics: true })],
                  }),
                ],
                theme,
                { columnSpan: 9 },
              ),
            ],
          }),
        ]),
    new TableRow({
      children: [
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              spacing: { ...DOCX_SPACING },
              children: [
                bodyRun('TOTAL ALOKASI WAKTU ATP (1 TAHUN AJARAN)', {
                  bold: true,
                  color: DOCX_TEXT_BLACK,
                }),
              ],
            }),
          ],
          theme,
          { columnSpan: 7, shading: theme.tint },
        ),
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [
                bodyRun(`${totals.atpTotalJp} JP`, {
                  bold: true,
                  color: theme.primary,
                }),
              ],
            }),
          ],
          theme,
          { shading: theme.tint },
        ),
        makeCell([makeSpacerParagraph()], theme, { shading: theme.tint }),
      ],
    }),
  ];

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: atpTableRows,
    }),
    ...makeBorderlessSignatureBlock(data, theme),
  );

  // =========================================================================
  // BAGIAN 2: PROGRAM TAHUNAN (PROTA) — HALAMAN BARU
  // =========================================================================
  children.push(
    ...makeSectionHeader('PROGRAM TAHUNAN (PROTA)', subtitle, true, theme),
    makeCompactIdentityTable(data, theme),
    makeSpacerParagraph(),
  );

  const protaHeaders: Array<[string, number]> = [
    ['No', 5],
    ['Semester', 10],
    ['Bab / Kegiatan', 22],
    ['Kode TP', 11],
    ['Ringkasan Materi', 28],
    ['Alokasi JP', 9],
    ['Keterangan', 15],
  ];

  let protaSeq = 1;
  const makeProtaDataRow = (item: ProtaRowItem, semLabel: string): TableRow =>
    new TableRow({
      children: [
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(String(protaSeq++))],
            }),
          ],
          theme,
          { widthPct: 5 },
        ),
        makeCell(
          [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(semLabel)] })],
          theme,
          { widthPct: 10 },
        ),
        makeCell(
          [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(safeText(item?.bab), { bold: true })] })],
          theme,
          { widthPct: 22 },
        ),
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(safeText(item?.kode_tp_terkait))],
            }),
          ],
          theme,
          { widthPct: 11 },
        ),
        makeCell(
          [
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(safeText(item?.ringkasan_materi))],
            }),
          ],
          theme,
          { widthPct: 28 },
        ),
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [
                bodyRun(`${safeNumber(item?.alokasi_jp, 0)} JP`, {
                  bold: true,
                }),
              ],
            }),
          ],
          theme,
          { widthPct: 9 },
        ),
        makeCell(
          [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun(safeText(item?.keterangan))] })],
          theme,
          { widthPct: 15 },
        ),
      ],
    });

  const makeProtaSummaryRow = (label: string, jpValue: number): TableRow =>
    new TableRow({
      children: [
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(label, { bold: true, color: DOCX_TEXT_BLACK })],
            }),
          ],
          theme,
          { columnSpan: 5, shading: theme.tint },
        ),
        makeCell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(`${jpValue} JP`, { bold: true, color: theme.primary })],
            }),
          ],
          theme,
          { shading: theme.tint },
        ),
        makeCell([makeSpacerParagraph()], theme, { shading: theme.tint }),
      ],
    });

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: protaHeaders.map(([label, widthPct]) =>
            makeCell(
              [
                new Paragraph({
                  alignment:
                    label === 'No' || label === 'Kode TP' || label === 'Alokasi JP'
                      ? AlignmentType.CENTER
                      : AlignmentType.LEFT,
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(label, { bold: true, color: theme.textOnPrimary })],
                }),
              ],
              theme,
              { widthPct, shading: theme.primary },
            ),
          ),
        }),
        ...protaGanjil.map((r) => makeProtaDataRow(r, 'Ganjil')),
        makeProtaSummaryRow(
          'Subtotal Alokasi Waktu Semester Ganjil',
          totals.protaGanjilJp,
        ),
        ...protaGenap.map((r) => makeProtaDataRow(r, 'Genap')),
        makeProtaSummaryRow(
          'Subtotal Alokasi Waktu Semester Genap',
          totals.protaGenapJp,
        ),
        makeProtaSummaryRow(
          'TOTAL ALOKASI WAKTU 1 TAHUN AJARAN',
          totals.protaTotalJp,
        ),
      ],
    }),
    ...makeBorderlessSignatureBlock(data, theme),
  );

  // =========================================================================
  // BAGIAN 3: PROGRAM SEMESTER GANJIL (PROMES) — HALAMAN BARU
  // =========================================================================
  const pekanGanjil = safeNumber(meta?.pekan_efektif_ganjil, 18);
  const jpMinggu = safeNumber(meta?.jp_per_minggu, 4);
  children.push(
    ...makeSectionHeader('PROGRAM SEMESTER GANJIL (PROMES)', subtitle, true, theme),
    makeCompactIdentityTable(data, theme, [
      'Pekan Efektif Ganjil',
      `${pekanGanjil} pekan × ${jpMinggu} JP/minggu = ${pekanGanjil * jpMinggu} JP`,
    ]),
    makeSpacerParagraph(),
    buildWordPromesMatrixTable(data, 'Ganjil', theme),
    ...makeBorderlessSignatureBlock(data, theme),
  );

  // =========================================================================
  // BAGIAN 4: PROGRAM SEMESTER GENAP (PROMES) — HALAMAN BARU
  // =========================================================================
  const pekanGenap = safeNumber(meta?.pekan_efektif_genap, 16);
  children.push(
    ...makeSectionHeader('PROGRAM SEMESTER GENAP (PROMES)', subtitle, true, theme),
    makeCompactIdentityTable(data, theme, [
      'Pekan Efektif Genap',
      `${pekanGenap} pekan × ${jpMinggu} JP/minggu = ${pekanGenap * jpMinggu} JP`,
    ]),
    makeSpacerParagraph(),
    buildWordPromesMatrixTable(data, 'Genap', theme),
    ...makeBorderlessSignatureBlock(data, theme),
  );

  return new Document({
    styles: DOCX_DEFAULT_STYLES,
    sections: [
      {
        properties: {
          page: {
            size: {
              width: A4_LANDSCAPE_WIDTH_TWIPS,
              height: A4_LANDSCAPE_HEIGHT_TWIPS,
              orientation: PageOrientation.LANDSCAPE,
            },
            margin: {
              top: MARGIN_15MM_TWIPS,
              bottom: MARGIN_15MM_TWIPS,
              left: MARGIN_15MM_TWIPS,
              right: MARGIN_15MM_TWIPS,
            },
          },
        },
        children,
      },
    ],
  });
}

export async function downloadAnnualWord(
  data: GenerateAnnualPlanResponse,
  themeColor?: DocThemeColor,
): Promise<string> {
  const doc = buildAnnualWordDocument(data, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildAnnualWordFilename(data);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}
