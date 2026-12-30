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
  type ISectionOptions,
} from 'docx';
import type {
  AssessmentQuestionItem,
  FullAssessmentPackage,
  KisiKisiItem,
} from '../types';
import {
  buildAssessmentExcelFilename,
  buildExamPaperOnlyDocxFilename,
  buildFullAssessmentDocxFilename,
  cleanItem,
  computeAssessmentRekap,
  formatNipDisplay,
  isEssayFormat,
  normalizeCognitiveLevel,
  stripLatexDollar,
} from './helpers';

const FONT_NAME = 'Calibri';
const BODY_SIZE = 21; // 10.5pt
const SMALL_SIZE = 19; // 9.5pt
const TABLE_SIZE = 18; // 9pt
const TITLE_SIZE = 26; // 13pt
const SUBTITLE_SIZE = 21; // 10.5pt

const NAVY_HEX = '1E3A8A';
const NAVY_SOFT_HEX = 'E8EEF9';
const INDIGO_CELL_HEX = 'EEF2FF';
const EMERALD_SOFT_HEX = 'ECFDF5';
const AMBER_SOFT_HEX = 'FFFBEB';
const ROSE_SOFT_HEX = 'FFF1F2';
const SLATE_HEADER_HEX = 'F1F5F9';
const SLATE_STIMULUS_HEX = 'F8FAFC';
const BORDER_HEX = 'CBD5E1';
const TEXT_DARK = '0F172A';
const TEXT_MUTED = '475569';

// A4 dimensions in twips (1 mm = 56.6929 twips)
const A4_PORTRAIT_WIDTH = 11906;
const A4_PORTRAIT_HEIGHT = 16838;
const A4_LANDSCAPE_WIDTH = 16838;
const A4_LANDSCAPE_HEIGHT = 11906;
const MARGIN_LANDSCAPE = 850; // ~1.5 cm
const MARGIN_PORTRAIT = 1020; // ~1.8 cm

const THIN_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
  left: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
  right: { style: BorderStyle.SINGLE, size: 4, color: BORDER_HEX },
} as const;

const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
} as const;

const CELL_MARGINS = {
  top: 75,
  bottom: 75,
  left: 110,
  right: 110,
} as const;

const DEFAULT_PETUNJUK_UMUM: readonly string[] = [
  'Berdoalah terlebih dahulu sebelum mulai mengerjakan soal asesmen.',
  'Tuliskan nama lengkap, kelas, dan nomor absen Anda pada kolom identitas yang tersedia.',
  'Bacalah setiap wacana, tabel, atau stimulus kontekstual secara saksama sebelum menjawab pertanyaan.',
  'Untuk soal Pilihan Ganda, pilihlah satu jawaban yang paling tepat (A, B, C, atau D).',
  'Untuk soal Uraian, tuliskan langkah analisis dan jawaban secara runtut, jelas, dan lengkap.',
  'Periksa kembali seluruh jawaban Anda sebelum dikumpulkan kepada guru.',
];

function safeText(value: unknown, fallback = '-'): string {
  const cleaned = stripLatexDollar(value, '').trim();
  return cleaned.length > 0 ? cleaned : fallback;
}

function isAssessmentAnonymous(pkg: FullAssessmentPackage): boolean {
  return Boolean(pkg.identitas_terkunci?.is_anonymous);
}

function resolvePackageContext(pkg: FullAssessmentPackage) {
  const isAnonymous = isAssessmentAnonymous(pkg);
  const id = pkg.identitas_terkunci;
  const meta = pkg.metadata_asesmen;
  const rekap = computeAssessmentRekap(pkg.kisi_kisi, pkg.items, pkg.rekap_proporsi);

  const subjectArea = safeText(id?.subject_area || meta?.subject_area, 'Mata Pelajaran');
  const gradeNum = meta?.grade_level || 7;
  const kelas = safeText(meta?.kelas, `Kelas ${gradeNum}`);
  const fase = safeText(meta?.fase, 'D');
  const semester = safeText(
    meta?.semester || pkg.app_settings?.active_semester,
    'Ganjil',
  );
  const tahunAjaran = safeText(
    meta?.tahun_ajaran || pkg.app_settings?.academic_year,
    '2026/2027',
  );
  const bab = safeText(meta?.chapter_title || meta?.bab, '-');
  const cpText = safeText(meta?.cp_text, '');
  const jenisAsesmen = safeText(
    meta?.assessment_type || meta?.jenis_asesmen,
    'Asesmen Sumatif Lingkup Materi (Akhir Bab)',
  );
  const durationMinutes = Number(meta?.duration_minutes) || 80;
  const alokasiWaktu = safeText(meta?.alokasi_waktu, `${durationMinutes} menit`);
  const tanggalDibuat = safeText(meta?.tanggal_dibuat, '');
  const petunjukUmum =
    Array.isArray(meta?.petunjuk_umum) && meta.petunjuk_umum.length > 0
      ? meta.petunjuk_umum.map((p) => cleanItem(p)).filter(Boolean)
      : [...DEFAULT_PETUNJUK_UMUM];

  return {
    isAnonymous,
    id,
    meta,
    rekap,
    subjectArea,
    gradeNum,
    kelas,
    fase,
    semester,
    tahunAjaran,
    bab,
    cpText,
    jenisAsesmen,
    durationMinutes,
    alokasiWaktu,
    tanggalDibuat,
    petunjukUmum,
  };
}

function textRun(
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
    font: FONT_NAME,
    size: options?.size ?? BODY_SIZE,
    bold: options?.bold ?? false,
    italics: options?.italics ?? false,
    underline: options?.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: options?.color ?? TEXT_DARK,
  });
}

function makeCell(
  children: Paragraph[],
  options?: {
    widthPct?: number;
    shading?: string;
    borders?: typeof THIN_BORDERS | typeof NO_BORDERS;
    columnSpan?: number;
    verticalAlign?: typeof VerticalAlign.TOP | typeof VerticalAlign.CENTER | typeof VerticalAlign.BOTTOM;
  },
): TableCell {
  return new TableCell({
    width: options?.widthPct
      ? { size: options.widthPct, type: WidthType.PERCENTAGE }
      : undefined,
    columnSpan: options?.columnSpan,
    verticalAlign: options?.verticalAlign ?? VerticalAlign.TOP,
    shading: options?.shading
      ? { type: ShadingType.CLEAR, color: 'auto', fill: options.shading }
      : undefined,
    borders: options?.borders ?? THIN_BORDERS,
    margins: CELL_MARGINS,
    children,
  });
}

function levelShading(level: string): string {
  const norm = normalizeCognitiveLevel(level);
  if (norm === 'HOTS') return ROSE_SOFT_HEX;
  if (norm === 'MOTS') return AMBER_SOFT_HEX;
  return EMERALD_SOFT_HEX;
}

function buildWordSignatureBlock(pkg: FullAssessmentPackage): Table {
  const ctx = resolvePackageContext(pkg);
  const principalNip = formatNipDisplay(
    ctx.id.principal_nip_type,
    ctx.id.principal_nip,
  );
  const teacherNip = formatNipDisplay(ctx.id.nip_type, ctx.id.nip);

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    },
    rows: [
      new TableRow({
        children: [
          makeCell(
            [
              new Paragraph({
                spacing: { after: 30 },
                children: [textRun('Mengetahui,', { size: SMALL_SIZE })],
              }),
              new Paragraph({
                spacing: { after: 110 },
                children: [textRun('Kepala Sekolah,', { size: SMALL_SIZE })],
              }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({
                spacing: { after: 25 },
                children: [
                  textRun(safeText(ctx.id.principal_name), {
                    bold: true,
                    underline: true,
                    size: SMALL_SIZE,
                  }),
                ],
              }),
              new Paragraph({
                children: [textRun(principalNip, { size: TABLE_SIZE, color: TEXT_MUTED })],
              }),
            ],
            { widthPct: 50, borders: NO_BORDERS },
          ),
          makeCell(
            [
              new Paragraph({
                spacing: { after: 30 },
                children: [
                  textRun(ctx.tanggalDibuat || '..........................., ...................', {
                    size: SMALL_SIZE,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { after: 110 },
                children: [textRun('Guru Mata Pelajaran,', { size: SMALL_SIZE })],
              }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({ children: [textRun(' ', { size: SMALL_SIZE })] }),
              new Paragraph({
                spacing: { after: 25 },
                children: [
                  textRun(safeText(ctx.id.full_name), {
                    bold: true,
                    underline: true,
                    size: SMALL_SIZE,
                  }),
                ],
              }),
              new Paragraph({
                children: [textRun(teacherNip, { size: TABLE_SIZE, color: TEXT_MUTED })],
              }),
            ],
            { widthPct: 50, borders: NO_BORDERS },
          ),
        ],
      }),
    ],
  });
}

function buildCompactIdentityTable(
  pairs: Array<[string, string]>,
): Table {
  const rows: TableRow[] = [];
  for (let i = 0; i < pairs.length; i += 2) {
    const left = pairs[i];
    const right = pairs[i + 1];
    rows.push(
      new TableRow({
        children: [
          makeCell(
            [
              new Paragraph({
                children: [textRun(left[0], { bold: true, size: TABLE_SIZE })],
              }),
            ],
            { widthPct: 18, shading: SLATE_HEADER_HEX },
          ),
          makeCell(
            [
              new Paragraph({
                children: [textRun(left[1], { size: TABLE_SIZE })],
              }),
            ],
            { widthPct: 32 },
          ),
          makeCell(
            [
              new Paragraph({
                children: [
                  textRun(right ? right[0] : '', { bold: true, size: TABLE_SIZE }),
                ],
              }),
            ],
            { widthPct: 18, shading: right ? SLATE_HEADER_HEX : undefined },
          ),
          makeCell(
            [
              new Paragraph({
                children: [textRun(right ? right[1] : '', { size: TABLE_SIZE })],
              }),
            ],
            { widthPct: 32 },
          ),
        ],
      }),
    );
  }
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows,
  });
}

/* ============================================================================
 * SECTION 1 (A4 LANDSCAPE): KISI-KISI ASESMEN BERBASIS ANALISIS
 * ============================================================================ */

function buildKisiKisiSection(pkg: FullAssessmentPackage): ISectionOptions {
  const ctx = resolvePackageContext(pkg);
  const teacherNip = formatNipDisplay(ctx.id.nip_type, ctx.id.nip);
  const proporsiText = `LOTS ${ctx.rekap.lots_count} (${ctx.rekap.lots_pct}%) · MOTS ${ctx.rekap.mots_count} (${ctx.rekap.mots_pct}%) · HOTS ${ctx.rekap.hots_count} (${ctx.rekap.hots_pct}%)`;

  const identityPairs: Array<[string, string]> = ctx.isAnonymous
    ? [
        ['Mata Pelajaran', ctx.subjectArea],
        ['Kelas / Fase', `${ctx.kelas} / Fase ${ctx.fase}`],
        ['Tahun Ajaran / Semester', `${ctx.tahunAjaran} / Semester ${ctx.semester}`],
        ['Bab Pembelajaran', ctx.bab],
        ['Alokasi Waktu', ctx.alokasiWaktu],
        ['Proporsi Kognitif', proporsiText],
      ]
    : [
        ['Nama Sekolah', safeText(ctx.id.school_name)],
        ['Penyusun', `${safeText(ctx.id.full_name)} (${teacherNip})`],
        ['Mata Pelajaran', ctx.subjectArea],
        ['Kelas / Fase', `${ctx.kelas} / Fase ${ctx.fase}`],
        ['Tahun Ajaran / Semester', `${ctx.tahunAjaran} / Semester ${ctx.semester}`],
        ['Bab Pembelajaran', ctx.bab],
        ['Alokasi Waktu', ctx.alokasiWaktu],
        ['Proporsi Kognitif', proporsiText],
      ];

  const kisiRows: KisiKisiItem[] = Array.isArray(pkg.kisi_kisi) ? pkg.kisi_kisi : [];

  const cpParagraphs: FileChild[] =
    ctx.cpText && ctx.cpText !== '-'
      ? [
          new Paragraph({
            spacing: { before: 110, after: 40 },
            children: [
              textRun('Capaian Pembelajaran (CP):', {
                bold: true,
                size: SMALL_SIZE,
                color: NAVY_HEX,
              }),
            ],
          }),
          ...ctx.cpText
            .split(/\r?\n/)
            .map((line) => line.trim())
            .filter(Boolean)
            .map((line) => {
              const colonIdx = line.indexOf(':');
              const runs =
                colonIdx > 0 && colonIdx <= 42
                  ? [
                      textRun(`${line.slice(0, colonIdx + 1)} `, {
                        bold: true,
                        size: SMALL_SIZE,
                        color: TEXT_DARK,
                      }),
                      textRun(line.slice(colonIdx + 1).trim(), {
                        size: SMALL_SIZE,
                        color: TEXT_DARK,
                      }),
                    ]
                  : [
                      textRun(line, {
                        size: SMALL_SIZE,
                        color: TEXT_DARK,
                      }),
                    ];
              return new Paragraph({
                spacing: { after: 35 },
                children: runs,
              });
            }),
        ]
      : [];

  const children: FileChild[] = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        textRun('KISI-KISI ASESMEN BERBASIS ANALISIS', {
          bold: true,
          size: TITLE_SIZE,
          color: NAVY_HEX,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 140 },
      border: {
        bottom: { style: BorderStyle.DOUBLE, size: 8, color: NAVY_HEX },
      },
      children: [
        textRun(`${ctx.jenisAsesmen.toUpperCase()} — ${ctx.subjectArea.toUpperCase()} (${ctx.bab.toUpperCase()})`, {
          bold: true,
          size: SUBTITLE_SIZE,
          color: TEXT_DARK,
        }),
      ],
    }),
    buildCompactIdentityTable(identityPairs),
    ...cpParagraphs,
    new Paragraph({ spacing: { before: 120, after: 60 }, children: [] }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: [
            ['No', 4],
            ['Tujuan Pembelajaran', 20],
            ['Materi Pokok', 13],
            ['Jenis Stimulus', 13],
            ['Indikator Soal', 22],
            ['Level & Bloom', 10],
            ['Bentuk Soal', 11],
            ['Skor', 7],
          ].map(([heading, pct]) =>
            makeCell(
              [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    textRun(String(heading), {
                      bold: true,
                      size: TABLE_SIZE,
                      color: 'FFFFFF',
                    }),
                  ],
                }),
              ],
              {
                widthPct: Number(pct),
                shading: NAVY_HEX,
                verticalAlign: VerticalAlign.CENTER,
              },
            ),
          ),
        }),
        ...(kisiRows.length > 0
          ? kisiRows.map((row, idx) => {
              const lvl = normalizeCognitiveLevel(row.level_kognitif || row.taksonomi_bloom);
              const bloom = safeText(row.taksonomi_bloom, '');
              const lvlText = bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl;
              return new TableRow({
                children: [
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          textRun(String(row.nomor_soal ?? idx + 1), {
                            bold: true,
                            size: TABLE_SIZE,
                          }),
                        ],
                      }),
                    ],
                    { widthPct: 4 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        children: [
                          textRun(safeText(row.tujuan_pembelajaran), { size: TABLE_SIZE }),
                        ],
                      }),
                    ],
                    { widthPct: 20 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        children: [textRun(safeText(row.materi_pokok), { size: TABLE_SIZE })],
                      }),
                    ],
                    { widthPct: 13 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        children: [
                          textRun(safeText(row.jenis_stimulus), { size: TABLE_SIZE }),
                        ],
                      }),
                    ],
                    { widthPct: 13 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        children: [
                          textRun(safeText(row.indikator_soal), { size: TABLE_SIZE }),
                        ],
                      }),
                    ],
                    { widthPct: 22 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          textRun(lvlText, {
                            bold: true,
                            size: TABLE_SIZE,
                          }),
                        ],
                      }),
                    ],
                    { widthPct: 10, shading: levelShading(lvl) },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [textRun(safeText(row.bentuk_soal), { size: TABLE_SIZE })],
                      }),
                    ],
                    { widthPct: 11 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          textRun(String(Number(row.bobot_skor) || 0), {
                            bold: true,
                            size: TABLE_SIZE,
                          }),
                        ],
                      }),
                    ],
                    { widthPct: 7 },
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
                        children: [textRun('Belum ada butir kisi-kisi.', { size: TABLE_SIZE })],
                      }),
                    ],
                    { columnSpan: 8 },
                  ),
                ],
              }),
            ]),
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun(
                      `REKAP PROPORSI (${ctx.rekap.total_soal} Soal: ${ctx.rekap.jumlah_pg} PG + ${ctx.rekap.jumlah_uraian} Uraian) — ${proporsiText}`,
                      { bold: true, size: TABLE_SIZE, color: NAVY_HEX },
                    ),
                  ],
                }),
              ],
              { columnSpan: 7, shading: NAVY_SOFT_HEX },
            ),
            makeCell(
              [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    textRun(String(ctx.rekap.skor_maksimal), {
                      bold: true,
                      size: TABLE_SIZE,
                      color: NAVY_HEX,
                    }),
                  ],
                }),
              ],
              { shading: NAVY_SOFT_HEX },
            ),
          ],
        }),
      ],
    }),
  ];

  if (!ctx.isAnonymous) {
    children.push(
      new Paragraph({ spacing: { before: 220, after: 40 }, children: [] }),
      buildWordSignatureBlock(pkg),
    );
  }

  return {
    properties: {
      page: {
        size: {
          width: A4_LANDSCAPE_WIDTH,
          height: A4_LANDSCAPE_HEIGHT,
          orientation: PageOrientation.LANDSCAPE,
        },
        margin: {
          top: MARGIN_LANDSCAPE,
          right: MARGIN_LANDSCAPE,
          bottom: MARGIN_LANDSCAPE,
          left: MARGIN_LANDSCAPE,
        },
      },
    },
    children,
  };
}

/* ============================================================================
 * SECTION 2 (A4 PORTRAIT): NASKAH SOAL ASESMEN (SIAP CETAK MURID)
 * ============================================================================ */

function buildStimulusBox(stimulus: string): Table {
  const lines = stimulus
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          makeCell(
            lines.length > 0
              ? lines.map(
                  (line, idx) =>
                    new Paragraph({
                      spacing: { after: idx === lines.length - 1 ? 20 : 50 },
                      children: [textRun(line, { size: SMALL_SIZE })],
                    }),
                )
              : [
                  new Paragraph({
                    children: [textRun(stimulus, { size: SMALL_SIZE })],
                  }),
                ],
            { widthPct: 100, shading: SLATE_STIMULUS_HEX },
          ),
        ],
      }),
    ],
  });
}

function buildExamPaperSection(pkg: FullAssessmentPackage): ISectionOptions {
  const ctx = resolvePackageContext(pkg);
  const pgItems = pkg.items.filter((it) => !isEssayFormat(it.bentuk_soal));
  const essayItems = pkg.items.filter((it) => isEssayFormat(it.bentuk_soal));

  const children: FileChild[] = [];

  if (!ctx.isAnonymous && safeText(ctx.id.school_name, '') !== '') {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 30 },
        children: [
          textRun(safeText(ctx.id.school_name).toUpperCase(), {
            bold: true,
            size: SUBTITLE_SIZE,
            color: TEXT_DARK,
          }),
        ],
      }),
    );
  }

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 35 },
      children: [
        textRun(ctx.jenisAsesmen.toUpperCase(), {
          bold: true,
          size: TITLE_SIZE,
          color: NAVY_HEX,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 150 },
      border: {
        bottom: { style: BorderStyle.DOUBLE, size: 8, color: NAVY_HEX },
      },
      children: [
        textRun(
          `MATA PELAJARAN: ${ctx.subjectArea.toUpperCase()} • ${ctx.kelas.toUpperCase()} (FASE ${ctx.fase}) • TAHUN AJARAN ${ctx.tahunAjaran}`,
          { bold: true, size: SMALL_SIZE, color: TEXT_DARK },
        ),
      ],
    }),
  );

  // Kotak Identitas Pengerjaan Murid
  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Nama Murid: ', { bold: true, size: SMALL_SIZE }),
                    textRun('....................................................', {
                      size: SMALL_SIZE,
                    }),
                  ],
                }),
              ],
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Mata Pelajaran: ', { bold: true, size: SMALL_SIZE }),
                    textRun(ctx.subjectArea, { size: SMALL_SIZE }),
                  ],
                }),
              ],
              { widthPct: 45 },
            ),
          ],
        }),
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Kelas / No. Absen: ', { bold: true, size: SMALL_SIZE }),
                    textRun('........................................', {
                      size: SMALL_SIZE,
                    }),
                  ],
                }),
              ],
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Alokasi Waktu: ', { bold: true, size: SMALL_SIZE }),
                    textRun(ctx.alokasiWaktu, { size: SMALL_SIZE }),
                  ],
                }),
              ],
              { widthPct: 45 },
            ),
          ],
        }),
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Bab / Lingkup Materi: ', { bold: true, size: SMALL_SIZE }),
                    textRun(ctx.bab, { size: SMALL_SIZE }),
                  ],
                }),
              ],
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  children: [
                    textRun('Semester / Tahun: ', { bold: true, size: SMALL_SIZE }),
                    textRun(`Semester ${ctx.semester} / ${ctx.tahunAjaran}`, {
                      size: SMALL_SIZE,
                    }),
                  ],
                }),
              ],
              { widthPct: 45 },
            ),
          ],
        }),
      ],
    }),
  );

  // Petunjuk Umum
  children.push(
    new Paragraph({
      spacing: { before: 150, after: 55 },
      children: [textRun('PETUNJUK UMUM:', { bold: true, size: SMALL_SIZE, color: NAVY_HEX })],
    }),
    ...ctx.petunjukUmum.map(
      (step, idx) =>
        new Paragraph({
          spacing: { after: 35 },
          indent: { left: 280, hanging: 220 },
          children: [
            textRun(`${idx + 1}. `, { bold: true, size: SMALL_SIZE }),
            textRun(step, { size: SMALL_SIZE }),
          ],
        }),
    ),
  );

  // I. PILIHAN GANDA
  if (pgItems.length > 0) {
    children.push(
      new Paragraph({
        spacing: { before: 200, after: 80 },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: NAVY_SOFT_HEX },
        children: [
          textRun('  I. PILIHAN GANDA — Pilihlah satu jawaban yang paling tepat (A, B, C, atau D)!', {
            bold: true,
            size: BODY_SIZE,
            color: NAVY_HEX,
          }),
        ],
      }),
    );

    pgItems.forEach((item, idx) => {
      const num = item.nomor_soal || idx + 1;
      const stimulusText = safeText(item.stimulus, '');
      if (stimulusText && stimulusText !== '-') {
        children.push(
          new Paragraph({
            spacing: { before: 120, after: 40 },
            children: [
              textRun(`Bacalah stimulus berikut untuk menjawab soal nomor ${num}:`, {
                italics: true,
                size: TABLE_SIZE,
                color: TEXT_MUTED,
              }),
            ],
          }),
          buildStimulusBox(stimulusText),
        );
      }

      children.push(
        new Paragraph({
          spacing: { before: 70, after: 45 },
          indent: { left: 300, hanging: 260 },
          children: [
            textRun(`${num}. `, { bold: true, size: BODY_SIZE }),
            textRun(cleanItem(safeText(item.pertanyaan)), { size: BODY_SIZE }),
          ],
        }),
      );

      const opsi = item.opsi ?? {};
      (['A', 'B', 'C', 'D'] as const).forEach((key) => {
        const val = safeText(opsi[key], '');
        if (val && val !== '-') {
          children.push(
            new Paragraph({
              spacing: { after: 28 },
              indent: { left: 520, hanging: 240 },
              children: [
                textRun(`${key}. `, { bold: true, size: SMALL_SIZE }),
                textRun(cleanItem(val), { size: SMALL_SIZE }),
              ],
            }),
          );
        }
      });
    });
  }

  // II. URAIAN
  if (essayItems.length > 0) {
    children.push(
      new Paragraph({
        spacing: { before: 220, after: 80 },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: NAVY_SOFT_HEX },
        children: [
          textRun('  II. URAIAN — Jawablah pertanyaan berikut secara runtut dan jelas!', {
            bold: true,
            size: BODY_SIZE,
            color: NAVY_HEX,
          }),
        ],
      }),
    );

    essayItems.forEach((item, idx) => {
      const num = item.nomor_soal || pgItems.length + idx + 1;
      const stimulusText = safeText(item.stimulus, '');
      if (stimulusText && stimulusText !== '-') {
        children.push(
          new Paragraph({
            spacing: { before: 120, after: 40 },
            children: [
              textRun(`Perhatikan stimulus berikut untuk menjawab soal uraian nomor ${num}:`, {
                italics: true,
                size: TABLE_SIZE,
                color: TEXT_MUTED,
              }),
            ],
          }),
          buildStimulusBox(stimulusText),
        );
      }

      const skorNote =
        typeof item.bobot_skor === 'number' && item.bobot_skor > 0
          ? ` (Skor maks: ${item.bobot_skor})`
          : '';

      children.push(
        new Paragraph({
          spacing: { before: 70, after: 90 },
          indent: { left: 300, hanging: 260 },
          children: [
            textRun(`${num}. `, { bold: true, size: BODY_SIZE }),
            textRun(cleanItem(safeText(item.pertanyaan)), { size: BODY_SIZE }),
            ...(skorNote
              ? [textRun(skorNote, { italics: true, size: TABLE_SIZE, color: TEXT_MUTED })]
              : []),
          ],
        }),
      );
    });
  }

  return {
    properties: {
      page: {
        size: {
          width: A4_PORTRAIT_WIDTH,
          height: A4_PORTRAIT_HEIGHT,
          orientation: PageOrientation.PORTRAIT,
        },
        margin: {
          top: MARGIN_PORTRAIT,
          right: MARGIN_PORTRAIT,
          bottom: MARGIN_PORTRAIT,
          left: MARGIN_PORTRAIT,
        },
      },
    },
    children,
  };
}

/* ============================================================================
 * SECTION 3 (A4 PORTRAIT): KUNCI JAWABAN, PEMBAHASAN & PEDOMAN PENSKORAN
 * ============================================================================ */

function buildAnswerKeySection(pkg: FullAssessmentPackage): ISectionOptions {
  const ctx = resolvePackageContext(pkg);
  const pgItems = pkg.items.filter((it) => !isEssayFormat(it.bentuk_soal));
  const essayItems = pkg.items.filter((it) => isEssayFormat(it.bentuk_soal));

  const children: FileChild[] = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        textRun('KUNCI JAWABAN, PEMBAHASAN & PEDOMAN PENSKORAN', {
          bold: true,
          size: TITLE_SIZE,
          color: NAVY_HEX,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 150 },
      border: {
        bottom: { style: BorderStyle.DOUBLE, size: 8, color: NAVY_HEX },
      },
      children: [
        textRun(
          `${ctx.subjectArea.toUpperCase()} • ${ctx.kelas.toUpperCase()} • ${ctx.bab.toUpperCase()} • TAHUN AJARAN ${ctx.tahunAjaran}`,
          { bold: true, size: SMALL_SIZE, color: TEXT_DARK },
        ),
      ],
    }),
  ];

  // A. Kunci Pilihan Ganda
  if (pgItems.length > 0) {
    children.push(
      new Paragraph({
        spacing: { before: 100, after: 70 },
        children: [
          textRun('A. Kunci Jawaban & Pembahasan Analitis Pilihan Ganda', {
            bold: true,
            size: BODY_SIZE,
            color: NAVY_HEX,
          }),
        ],
      }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            tableHeader: true,
            children: [
              ['No', 7],
              ['Level', 14],
              ['Kunci', 10],
              ['Pembahasan Analitis', 59],
              ['Skor', 10],
            ].map(([label, pct]) =>
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      textRun(String(label), {
                        bold: true,
                        size: TABLE_SIZE,
                        color: 'FFFFFF',
                      }),
                    ],
                  }),
                ],
                { widthPct: Number(pct), shading: NAVY_HEX },
              ),
            ),
          }),
          ...pgItems.map((item) => {
            const lvl = normalizeCognitiveLevel(item.level_kognitif || item.taksonomi_bloom);
            const bloom = safeText(item.taksonomi_bloom, '');
            return new TableRow({
              children: [
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(String(item.nomor_soal), { bold: true, size: TABLE_SIZE }),
                      ],
                    }),
                  ],
                  { widthPct: 7 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl, {
                          bold: true,
                          size: TABLE_SIZE,
                        }),
                      ],
                    }),
                  ],
                  { widthPct: 14, shading: levelShading(lvl) },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(safeText(item.kunci_jawaban), {
                          bold: true,
                          size: TABLE_SIZE,
                          color: NAVY_HEX,
                        }),
                      ],
                    }),
                  ],
                  { widthPct: 10 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      children: [
                        textRun(
                          safeText(item.pembahasan || item.pedoman_penskoran),
                          { size: TABLE_SIZE },
                        ),
                      ],
                    }),
                  ],
                  { widthPct: 59 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(String(Number(item.bobot_skor) || 2), {
                          bold: true,
                          size: TABLE_SIZE,
                        }),
                      ],
                    }),
                  ],
                  { widthPct: 10 },
                ),
              ],
            });
          }),
        ],
      }),
    );
  }

  // B. Kunci & Rubrik Uraian
  if (essayItems.length > 0) {
    children.push(
      new Paragraph({
        spacing: { before: 180, after: 70 },
        children: [
          textRun('B. Kunci Jawaban Model & Pedoman Penskoran Uraian', {
            bold: true,
            size: BODY_SIZE,
            color: NAVY_HEX,
          }),
        ],
      }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            tableHeader: true,
            children: [
              ['No', 6],
              ['Level', 12],
              ['Kunci Jawaban Model', 36],
              ['Pedoman Pembagian Skor', 36],
              ['Skor Maks', 10],
            ].map(([label, pct]) =>
              makeCell(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                      textRun(String(label), {
                        bold: true,
                        size: TABLE_SIZE,
                        color: 'FFFFFF',
                      }),
                    ],
                  }),
                ],
                { widthPct: Number(pct), shading: NAVY_HEX },
              ),
            ),
          }),
          ...essayItems.map((item) => {
            const lvl = normalizeCognitiveLevel(item.level_kognitif || item.taksonomi_bloom);
            const bloom = safeText(item.taksonomi_bloom, '');
            return new TableRow({
              children: [
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(String(item.nomor_soal), { bold: true, size: TABLE_SIZE }),
                      ],
                    }),
                  ],
                  { widthPct: 6 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl, {
                          bold: true,
                          size: TABLE_SIZE,
                        }),
                      ],
                    }),
                  ],
                  { widthPct: 12, shading: levelShading(lvl) },
                ),
                makeCell(
                  [
                    new Paragraph({
                      children: [textRun(safeText(item.kunci_jawaban), { size: TABLE_SIZE })],
                    }),
                  ],
                  { widthPct: 36 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      children: [
                        textRun(
                          safeText(item.pedoman_penskoran || item.pembahasan),
                          { size: TABLE_SIZE },
                        ),
                      ],
                    }),
                  ],
                  { widthPct: 36 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        textRun(String(Number(item.bobot_skor) || 5), {
                          bold: true,
                          size: TABLE_SIZE,
                        }),
                      ],
                    }),
                  ],
                  { widthPct: 10 },
                ),
              ],
            });
          }),
        ],
      }),
    );
  }

  // Kotak Rumus Konversi Nilai Akhir
  children.push(
    new Paragraph({ spacing: { before: 180, after: 40 }, children: [] }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  spacing: { after: 35 },
                  children: [
                    textRun('RUMUS PENILAIAN AKHIR MURID (SKALA 0–100):', {
                      bold: true,
                      size: SMALL_SIZE,
                      color: NAVY_HEX,
                    }),
                  ],
                }),
                new Paragraph({
                  children: [
                    textRun(
                      `Nilai Akhir = (Skor Perolehan / Skor Maksimal) × 100   |   Total Skor Maksimal Paket = ${ctx.rekap.skor_maksimal}`,
                      { bold: true, size: BODY_SIZE },
                    ),
                  ],
                }),
              ],
              { widthPct: 100, shading: INDIGO_CELL_HEX },
            ),
          ],
        }),
      ],
    }),
  );

  if (!ctx.isAnonymous) {
    children.push(
      new Paragraph({ spacing: { before: 220, after: 40 }, children: [] }),
      buildWordSignatureBlock(pkg),
    );
  }

  return {
    properties: {
      page: {
        size: {
          width: A4_PORTRAIT_WIDTH,
          height: A4_PORTRAIT_HEIGHT,
          orientation: PageOrientation.PORTRAIT,
        },
        margin: {
          top: MARGIN_PORTRAIT,
          right: MARGIN_PORTRAIT,
          bottom: MARGIN_PORTRAIT,
          left: MARGIN_PORTRAIT,
        },
      },
    },
    children,
  };
}

export function buildFullAssessmentDocument(pkg: FullAssessmentPackage): Document {
  return new Document({
    sections: [
      buildKisiKisiSection(pkg),
      buildExamPaperSection(pkg),
      buildAnswerKeySection(pkg),
    ],
  });
}

export function buildExamPaperOnlyDocument(pkg: FullAssessmentPackage): Document {
  return new Document({
    sections: [buildExamPaperSection(pkg)],
  });
}

/* ============================================================================
 * EXCEL KISI-KISI & KUNCI EDITABLE (.xlsx) — 2 SHEETS
 * ============================================================================ */

export function buildAssessmentWorkbook(pkg: FullAssessmentPackage): XLSX.WorkBook {
  const ctx = resolvePackageContext(pkg);
  const teacherNip = formatNipDisplay(ctx.id.nip_type, ctx.id.nip);
  const principalNip = formatNipDisplay(
    ctx.id.principal_nip_type,
    ctx.id.principal_nip,
  );
  const proporsiText = `LOTS: ${ctx.rekap.lots_count} (${ctx.rekap.lots_pct}%) | MOTS: ${ctx.rekap.mots_count} (${ctx.rekap.mots_pct}%) | HOTS: ${ctx.rekap.hots_count} (${ctx.rekap.hots_pct}%)`;

  const wb = XLSX.utils.book_new();

  // ---- SHEET 1: Kisi-Kisi Asesmen ----
  const sheet1Rows: Array<Array<string | number>> = [];
  const sheet1Merges: XLSX.Range[] = [];

  sheet1Rows.push(['KISI-KISI ASESMEN BERBASIS ANALISIS', '', '', '', '', '', '', '']);
  sheet1Merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 7 } });
  sheet1Rows.push([
    `${ctx.jenisAsesmen.toUpperCase()} — ${ctx.subjectArea.toUpperCase()}`,
    '',
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  sheet1Merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 7 } });
  sheet1Rows.push([]);

  if (!ctx.isAnonymous) {
    sheet1Rows.push(['Nama Sekolah', ctx.id.school_name, '', '', 'Penyusun', `${ctx.id.full_name} (${teacherNip})`, '', '']);
  }
  sheet1Rows.push(['Mata Pelajaran', ctx.subjectArea, '', '', 'Kelas / Fase', `${ctx.kelas} / Fase ${ctx.fase}`, '', '']);
  sheet1Rows.push(['Tahun Ajaran', `${ctx.tahunAjaran} / Semester ${ctx.semester}`, '', '', 'Alokasi Waktu', ctx.alokasiWaktu, '', '']);
  sheet1Rows.push(['Bab Pembelajaran', ctx.bab, '', '', 'Proporsi Kognitif', proporsiText, '', '']);
  if (ctx.cpText && ctx.cpText !== '-') {
    const cpRowIdx = sheet1Rows.length;
    sheet1Rows.push(['Capaian Pembelajaran', ctx.cpText, '', '', '', '', '', '']);
    sheet1Merges.push({ s: { r: cpRowIdx, c: 1 }, e: { r: cpRowIdx, c: 7 } });
  }
  sheet1Rows.push([]);

  sheet1Rows.push([
    'No',
    'Tujuan Pembelajaran',
    'Materi Pokok',
    'Jenis Stimulus',
    'Indikator Soal',
    'Level Kognitif & Bloom',
    'Bentuk Soal',
    'Bobot Skor',
  ]);

  const kisiRows = Array.isArray(pkg.kisi_kisi) ? pkg.kisi_kisi : [];
  kisiRows.forEach((row, idx) => {
    const lvl = normalizeCognitiveLevel(row.level_kognitif || row.taksonomi_bloom);
    const bloom = safeText(row.taksonomi_bloom, '');
    sheet1Rows.push([
      row.nomor_soal ?? idx + 1,
      safeText(row.tujuan_pembelajaran),
      safeText(row.materi_pokok),
      safeText(row.jenis_stimulus),
      safeText(row.indikator_soal),
      bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl,
      safeText(row.bentuk_soal),
      Number(row.bobot_skor) || 0,
    ]);
  });

  const totalRowIdx = sheet1Rows.length;
  sheet1Rows.push([
    `TOTAL (${ctx.rekap.total_soal} Soal: ${ctx.rekap.jumlah_pg} PG + ${ctx.rekap.jumlah_uraian} Uraian | ${proporsiText})`,
    '',
    '',
    '',
    '',
    '',
    'Skor Maksimal',
    ctx.rekap.skor_maksimal,
  ]);
  sheet1Merges.push({ s: { r: totalRowIdx, c: 0 }, e: { r: totalRowIdx, c: 5 } });

  if (!ctx.isAnonymous) {
    sheet1Rows.push([]);
    sheet1Rows.push([]);
    sheet1Rows.push(['', 'Mengetahui,', '', '', '', ctx.tanggalDibuat || '', '', '']);
    sheet1Rows.push(['', 'Kepala Sekolah,', '', '', '', 'Guru Mata Pelajaran,', '', '']);
    sheet1Rows.push([]);
    sheet1Rows.push([]);
    sheet1Rows.push(['', safeText(ctx.id.principal_name), '', '', '', safeText(ctx.id.full_name), '', '']);
    sheet1Rows.push(['', principalNip, '', '', '', teacherNip, '', '']);
  }

  const ws1 = XLSX.utils.aoa_to_sheet(sheet1Rows);
  ws1['!merges'] = sheet1Merges;
  ws1['!cols'] = [
    { wch: 6 },
    { wch: 36 },
    { wch: 24 },
    { wch: 24 },
    { wch: 42 },
    { wch: 18 },
    { wch: 16 },
    { wch: 12 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, 'Kisi-Kisi Asesmen');

  // ---- SHEET 2: Kunci & Penskoran ----
  const sheet2Rows: Array<Array<string | number>> = [];
  const sheet2Merges: XLSX.Range[] = [];

  sheet2Rows.push(['KUNCI JAWABAN, PEMBAHASAN & PEDOMAN PENSKORAN', '', '', '', '', '', '', '']);
  sheet2Merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 7 } });
  sheet2Rows.push([
    `${ctx.subjectArea} • ${ctx.kelas} • ${ctx.bab} • Tahun Ajaran ${ctx.tahunAjaran} / Semester ${ctx.semester}`,
    '',
    '',
    '',
    '',
    '',
    '',
    '',
  ]);
  sheet2Merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 7 } });
  sheet2Rows.push([]);

  sheet2Rows.push([
    'No',
    'Bentuk Soal',
    'Level Kognitif',
    'Taksonomi Bloom',
    'Kunci Jawaban',
    'Pembahasan Singkat',
    'Pedoman Penskoran',
    'Bobot Skor',
  ]);

  const sortedItems: AssessmentQuestionItem[] = [...pkg.items].sort(
    (a, b) => a.nomor_soal - b.nomor_soal,
  );
  sortedItems.forEach((item) => {
    sheet2Rows.push([
      item.nomor_soal,
      safeText(item.bentuk_soal),
      normalizeCognitiveLevel(item.level_kognitif || item.taksonomi_bloom),
      safeText(item.taksonomi_bloom),
      safeText(item.kunci_jawaban),
      safeText(item.pembahasan),
      safeText(item.pedoman_penskoran || (isEssayFormat(item.bentuk_soal) ? '-' : 'Jawaban benar mendapat skor penuh; salah/kosong skor 0.')),
      Number(item.bobot_skor) || (isEssayFormat(item.bentuk_soal) ? 5 : 2),
    ]);
  });

  const s2TotalIdx = sheet2Rows.length;
  sheet2Rows.push([
    'Rumus Penilaian Akhir: Nilai Akhir = (Skor Perolehan / Skor Maksimal) × 100',
    '',
    '',
    '',
    '',
    '',
    'Skor Maksimal',
    ctx.rekap.skor_maksimal,
  ]);
  sheet2Merges.push({ s: { r: s2TotalIdx, c: 0 }, e: { r: s2TotalIdx, c: 5 } });

  const ws2 = XLSX.utils.aoa_to_sheet(sheet2Rows);
  ws2['!merges'] = sheet2Merges;
  ws2['!cols'] = [
    { wch: 6 },
    { wch: 16 },
    { wch: 14 },
    { wch: 16 },
    { wch: 30 },
    { wch: 44 },
    { wch: 44 },
    { wch: 12 },
  ];
  XLSX.utils.book_append_sheet(wb, ws2, 'Kunci & Penskoran');

  return wb;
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

export async function downloadFullAssessmentDocx(
  pkg: FullAssessmentPackage,
): Promise<string> {
  const doc = buildFullAssessmentDocument(pkg);
  const blob = await Packer.toBlob(doc);
  const filename = buildFullAssessmentDocxFilename(pkg);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export async function downloadExamPaperOnlyDocx(
  pkg: FullAssessmentPackage,
): Promise<string> {
  const doc = buildExamPaperOnlyDocument(pkg);
  const blob = await Packer.toBlob(doc);
  const filename = buildExamPaperOnlyDocxFilename(pkg);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export function downloadAssessmentExcel(pkg: FullAssessmentPackage): string {
  const wb = buildAssessmentWorkbook(pkg);
  const arrayBuf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const blob = new Blob([arrayBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const filename = buildAssessmentExcelFilename(pkg);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}
