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

// A4 dimensions in twips (1 mm = 56.6929 twips)
const A4_PORTRAIT_WIDTH = 11906;
const A4_PORTRAIT_HEIGHT = 16838;
const A4_LANDSCAPE_WIDTH = 16838;
const A4_LANDSCAPE_HEIGHT = 11906;
const MARGIN_LANDSCAPE = 850; // ~1.5 cm
const MARGIN_PORTRAIT = 1020; // ~1.8 cm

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
    verticalAlign?:
      | typeof VerticalAlign.TOP
      | typeof VerticalAlign.CENTER
      | typeof VerticalAlign.BOTTOM;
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
    borders: options?.borderless ? DOCX_NO_BORDERS : makeThemedBorders(theme),
    margins: DOCX_CELL_MARGINS,
    children,
  });
}

function buildWordSignatureBlock(
  pkg: FullAssessmentPackage,
  theme: DocThemePalette,
): Table {
  const ctx = resolvePackageContext(pkg);
  const principalNip = formatNipDisplay(
    ctx.id.principal_nip_type,
    ctx.id.principal_nip,
  );
  const teacherNip = formatNipDisplay(ctx.id.nip_type, ctx.id.nip);

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: DOCX_TABLE_NO_BORDERS,
    rows: [
      new TableRow({
        children: [
          makeCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun('Mengetahui,')],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun('Kepala Sekolah,')],
              }),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [
                  textRun(safeText(ctx.id.principal_name), {
                    bold: true,
                    underline: true,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun(principalNip, { color: DOCX_TEXT_MUTED })],
              }),
            ],
            theme,
            { widthPct: 50, borderless: true },
          ),
          makeCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [
                  textRun(ctx.tanggalDibuat || '..........................., ...................'),
                ],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun('Guru Mata Pelajaran,')],
              }),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [
                  textRun(safeText(ctx.id.full_name), {
                    bold: true,
                    underline: true,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun(teacherNip, { color: DOCX_TEXT_MUTED })],
              }),
            ],
            theme,
            { widthPct: 50, borderless: true },
          ),
        ],
      }),
    ],
  });
}

function buildCompactIdentityTable(
  pairs: Array<[string, string]>,
  theme: DocThemePalette,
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
                spacing: { ...DOCX_SPACING },
                children: [textRun(left[0], { bold: true })],
              }),
            ],
            theme,
            { widthPct: 18, shading: theme.tint },
          ),
          makeCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun(left[1])],
              }),
            ],
            theme,
            { widthPct: 32 },
          ),
          makeCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun(right ? right[0] : '', { bold: true })],
              }),
            ],
            theme,
            { widthPct: 18, shading: right ? theme.tint : undefined },
          ),
          makeCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [textRun(right ? right[1] : '')],
              }),
            ],
            theme,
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

function buildKisiKisiSection(
  pkg: FullAssessmentPackage,
  theme: DocThemePalette,
): ISectionOptions {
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
          makeSpacerParagraph(),
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [
              textRun('Capaian Pembelajaran (CP):', {
                bold: true,
                color: theme.primary,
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
                      textRun(`${line.slice(0, colonIdx + 1)} `, { bold: true }),
                      textRun(line.slice(colonIdx + 1).trim()),
                    ]
                  : [textRun(line)];
              return new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: runs,
              });
            }),
        ]
      : [];

  const children: FileChild[] = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        textRun('KISI-KISI ASESMEN BERBASIS ANALISIS', {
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
        textRun(`${ctx.jenisAsesmen.toUpperCase()} — ${ctx.subjectArea.toUpperCase()} (${ctx.bab.toUpperCase()})`, {
          bold: true,
          color: DOCX_TEXT_BLACK,
        }),
      ],
    }),
    makeSpacerParagraph(),
    buildCompactIdentityTable(identityPairs, theme),
    ...cpParagraphs,
    makeSpacerParagraph(),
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
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun(String(heading), {
                      bold: true,
                      color: theme.textOnPrimary,
                    }),
                  ],
                }),
              ],
              theme,
              {
                widthPct: Number(pct),
                shading: theme.primary,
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
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(String(row.nomor_soal ?? idx + 1), { bold: true })],
                      }),
                    ],
                    theme,
                    { widthPct: 4 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(safeText(row.tujuan_pembelajaran))],
                      }),
                    ],
                    theme,
                    { widthPct: 20 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(safeText(row.materi_pokok))],
                      }),
                    ],
                    theme,
                    { widthPct: 13 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(safeText(row.jenis_stimulus))],
                      }),
                    ],
                    theme,
                    { widthPct: 13 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(safeText(row.indikator_soal))],
                      }),
                    ],
                    theme,
                    { widthPct: 22 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(lvlText, { bold: true })],
                      }),
                    ],
                    theme,
                    { widthPct: 10, shading: theme.tint },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(safeText(row.bentuk_soal))],
                      }),
                    ],
                    theme,
                    { widthPct: 11 },
                  ),
                  makeCell(
                    [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { ...DOCX_SPACING },
                        children: [textRun(String(Number(row.bobot_skor) || 0), { bold: true })],
                      }),
                    ],
                    theme,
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
                        spacing: { ...DOCX_SPACING },
                        children: [textRun('Belum ada butir kisi-kisi.')],
                      }),
                    ],
                    theme,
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
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun(
                      `REKAP PROPORSI (${ctx.rekap.total_soal} Soal: ${ctx.rekap.jumlah_pg} PG + ${ctx.rekap.jumlah_uraian} Uraian) — ${proporsiText}`,
                      { bold: true, color: DOCX_TEXT_BLACK },
                    ),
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
                    textRun(String(ctx.rekap.skor_maksimal), {
                      bold: true,
                      color: theme.primary,
                    }),
                  ],
                }),
              ],
              theme,
              { shading: theme.tint },
            ),
          ],
        }),
      ],
    }),
  ];

  if (!ctx.isAnonymous) {
    children.push(makeSpacerParagraph(), buildWordSignatureBlock(pkg, theme));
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

function buildStimulusBox(stimulus: string, theme: DocThemePalette): Table {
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
                  (line) =>
                    new Paragraph({
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(line)],
                    }),
                )
              : [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [textRun(stimulus)],
                  }),
                ],
            theme,
            { widthPct: 100, shading: theme.tint },
          ),
        ],
      }),
    ],
  });
}

function buildExamPaperSection(
  pkg: FullAssessmentPackage,
  theme: DocThemePalette,
): ISectionOptions {
  const ctx = resolvePackageContext(pkg);
  const pgItems = pkg.items.filter((it) => !isEssayFormat(it.bentuk_soal));
  const essayItems = pkg.items.filter((it) => isEssayFormat(it.bentuk_soal));

  const children: FileChild[] = [];

  if (!ctx.isAnonymous && safeText(ctx.id.school_name, '') !== '') {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { ...DOCX_SPACING },
        children: [
          textRun(safeText(ctx.id.school_name).toUpperCase(), {
            bold: true,
            color: DOCX_TEXT_BLACK,
          }),
        ],
      }),
    );
  }

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        textRun(ctx.jenisAsesmen.toUpperCase(), {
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
        textRun(
          `MATA PELAJARAN: ${ctx.subjectArea.toUpperCase()} • ${ctx.kelas.toUpperCase()} (FASE ${ctx.fase}) • TAHUN AJARAN ${ctx.tahunAjaran}`,
          { bold: true, color: DOCX_TEXT_BLACK },
        ),
      ],
    }),
    makeSpacerParagraph(),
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
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Nama Murid: ', { bold: true }),
                    textRun('....................................................'),
                  ],
                }),
              ],
              theme,
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Mata Pelajaran: ', { bold: true }),
                    textRun(ctx.subjectArea),
                  ],
                }),
              ],
              theme,
              { widthPct: 45 },
            ),
          ],
        }),
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Kelas / No. Absen: ', { bold: true }),
                    textRun('........................................'),
                  ],
                }),
              ],
              theme,
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Alokasi Waktu: ', { bold: true }),
                    textRun(ctx.alokasiWaktu),
                  ],
                }),
              ],
              theme,
              { widthPct: 45 },
            ),
          ],
        }),
        new TableRow({
          children: [
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Bab / Lingkup Materi: ', { bold: true }),
                    textRun(ctx.bab),
                  ],
                }),
              ],
              theme,
              { widthPct: 55 },
            ),
            makeCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun('Semester / Tahun: ', { bold: true }),
                    textRun(`Semester ${ctx.semester} / ${ctx.tahunAjaran}`),
                  ],
                }),
              ],
              theme,
              { widthPct: 45 },
            ),
          ],
        }),
      ],
    }),
  );

  // Petunjuk Umum
  children.push(
    makeSpacerParagraph(),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [textRun('PETUNJUK UMUM:', { bold: true, color: theme.primary })],
    }),
    ...ctx.petunjukUmum.map(
      (step, idx) =>
        new Paragraph({
          spacing: { ...DOCX_SPACING },
          indent: { left: 280, hanging: 220 },
          children: [
            textRun(`${idx + 1}. `, { bold: true }),
            textRun(step),
          ],
        }),
    ),
  );

  // I. PILIHAN GANDA
  if (pgItems.length > 0) {
    children.push(
      makeSpacerParagraph(),
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: theme.tint },
        children: [
          textRun('  I. PILIHAN GANDA — Pilihlah satu jawaban yang paling tepat (A, B, C, atau D)!', {
            bold: true,
            color: theme.primary,
          }),
        ],
      }),
    );

    pgItems.forEach((item, idx) => {
      const num = item.nomor_soal || idx + 1;
      const stimulusText = safeText(item.stimulus, '');
      children.push(makeSpacerParagraph());
      if (stimulusText && stimulusText !== '-') {
        children.push(
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [
              textRun(`Bacalah stimulus berikut untuk menjawab soal nomor ${num}:`, {
                italics: true,
                color: DOCX_TEXT_MUTED,
              }),
            ],
          }),
          buildStimulusBox(stimulusText, theme),
        );
      }

      children.push(
        new Paragraph({
          spacing: { ...DOCX_SPACING },
          indent: { left: 300, hanging: 260 },
          children: [
            textRun(`${num}. `, { bold: true }),
            textRun(cleanItem(safeText(item.pertanyaan))),
          ],
        }),
      );

      const opsi = item.opsi ?? {};
      (['A', 'B', 'C', 'D'] as const).forEach((key) => {
        const val = safeText(opsi[key], '');
        if (val && val !== '-') {
          children.push(
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 520, hanging: 240 },
              children: [
                textRun(`${key}. `, { bold: true }),
                textRun(cleanItem(val)),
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
      makeSpacerParagraph(),
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: theme.tint },
        children: [
          textRun('  II. URAIAN — Jawablah pertanyaan berikut secara runtut dan jelas!', {
            bold: true,
            color: theme.primary,
          }),
        ],
      }),
    );

    essayItems.forEach((item, idx) => {
      const num = item.nomor_soal || pgItems.length + idx + 1;
      const stimulusText = safeText(item.stimulus, '');
      children.push(makeSpacerParagraph());
      if (stimulusText && stimulusText !== '-') {
        children.push(
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [
              textRun(`Perhatikan stimulus berikut untuk menjawab soal uraian nomor ${num}:`, {
                italics: true,
                color: DOCX_TEXT_MUTED,
              }),
            ],
          }),
          buildStimulusBox(stimulusText, theme),
        );
      }

      const skorNote =
        typeof item.bobot_skor === 'number' && item.bobot_skor > 0
          ? ` (Skor maks: ${item.bobot_skor})`
          : '';

      children.push(
        new Paragraph({
          spacing: { ...DOCX_SPACING },
          indent: { left: 300, hanging: 260 },
          children: [
            textRun(`${num}. `, { bold: true }),
            textRun(cleanItem(safeText(item.pertanyaan))),
            ...(skorNote
              ? [textRun(skorNote, { italics: true, color: DOCX_TEXT_MUTED })]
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

function buildAnswerKeySection(
  pkg: FullAssessmentPackage,
  theme: DocThemePalette,
): ISectionOptions {
  const ctx = resolvePackageContext(pkg);
  const pgItems = pkg.items.filter((it) => !isEssayFormat(it.bentuk_soal));
  const essayItems = pkg.items.filter((it) => isEssayFormat(it.bentuk_soal));

  const children: FileChild[] = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        textRun('KUNCI JAWABAN, PEMBAHASAN & PEDOMAN PENSKORAN', {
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
        textRun(
          `${ctx.subjectArea.toUpperCase()} • ${ctx.kelas.toUpperCase()} • ${ctx.bab.toUpperCase()} • TAHUN AJARAN ${ctx.tahunAjaran}`,
          { bold: true, color: DOCX_TEXT_BLACK },
        ),
      ],
    }),
    makeSpacerParagraph(),
  ];

  // A. Kunci Pilihan Ganda
  if (pgItems.length > 0) {
    children.push(
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        children: [
          textRun('A. Kunci Jawaban & Pembahasan Analitis Pilihan Ganda', {
            bold: true,
            color: theme.primary,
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
                    spacing: { ...DOCX_SPACING },
                    children: [
                      textRun(String(label), {
                        bold: true,
                        color: theme.textOnPrimary,
                      }),
                    ],
                  }),
                ],
                theme,
                { widthPct: Number(pct), shading: theme.primary },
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
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(String(item.nomor_soal), { bold: true })],
                    }),
                  ],
                  theme,
                  { widthPct: 7 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { ...DOCX_SPACING },
                      children: [
                        textRun(bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl, {
                          bold: true,
                        }),
                      ],
                    }),
                  ],
                  theme,
                  { widthPct: 14, shading: theme.tint },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { ...DOCX_SPACING },
                      children: [
                        textRun(safeText(item.kunci_jawaban), {
                          bold: true,
                          color: theme.primary,
                        }),
                      ],
                    }),
                  ],
                  theme,
                  { widthPct: 10 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { ...DOCX_SPACING },
                      children: [
                        textRun(safeText(item.pembahasan || item.pedoman_penskoran)),
                      ],
                    }),
                  ],
                  theme,
                  { widthPct: 59 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(String(Number(item.bobot_skor) || 2), { bold: true })],
                    }),
                  ],
                  theme,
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
      makeSpacerParagraph(),
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        children: [
          textRun('B. Kunci Jawaban Model & Pedoman Penskoran Uraian', {
            bold: true,
            color: theme.primary,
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
                    spacing: { ...DOCX_SPACING },
                    children: [
                      textRun(String(label), {
                        bold: true,
                        color: theme.textOnPrimary,
                      }),
                    ],
                  }),
                ],
                theme,
                { widthPct: Number(pct), shading: theme.primary },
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
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(String(item.nomor_soal), { bold: true })],
                    }),
                  ],
                  theme,
                  { widthPct: 6 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { ...DOCX_SPACING },
                      children: [
                        textRun(bloom && bloom !== '-' ? `${lvl} (${bloom})` : lvl, {
                          bold: true,
                        }),
                      ],
                    }),
                  ],
                  theme,
                  { widthPct: 12, shading: theme.tint },
                ),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(safeText(item.kunci_jawaban))],
                    }),
                  ],
                  theme,
                  { widthPct: 36 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      spacing: { ...DOCX_SPACING },
                      children: [
                        textRun(safeText(item.pedoman_penskoran || item.pembahasan)),
                      ],
                    }),
                  ],
                  theme,
                  { widthPct: 36 },
                ),
                makeCell(
                  [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      spacing: { ...DOCX_SPACING },
                      children: [textRun(String(Number(item.bobot_skor) || 5), { bold: true })],
                    }),
                  ],
                  theme,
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
                    textRun('RUMUS PENILAIAN AKHIR MURID (SKALA 0–100):', {
                      bold: true,
                      color: theme.primary,
                    }),
                  ],
                }),
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    textRun(
                      `Nilai Akhir = (Skor Perolehan / Skor Maksimal) × 100   |   Total Skor Maksimal Paket = ${ctx.rekap.skor_maksimal}`,
                      { bold: true },
                    ),
                  ],
                }),
              ],
              theme,
              { widthPct: 100, shading: theme.tint },
            ),
          ],
        }),
      ],
    }),
  );

  if (!ctx.isAnonymous) {
    children.push(makeSpacerParagraph(), buildWordSignatureBlock(pkg, theme));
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

export function buildFullAssessmentDocument(
  pkg: FullAssessmentPackage,
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  return new Document({
    styles: DOCX_DEFAULT_STYLES,
    sections: [
      buildKisiKisiSection(pkg, theme),
      buildExamPaperSection(pkg, theme),
      buildAnswerKeySection(pkg, theme),
    ],
  });
}

export function buildExamPaperOnlyDocument(
  pkg: FullAssessmentPackage,
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  return new Document({
    styles: DOCX_DEFAULT_STYLES,
    sections: [buildExamPaperSection(pkg, theme)],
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
  themeColor?: DocThemeColor,
): Promise<string> {
  const doc = buildFullAssessmentDocument(pkg, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildFullAssessmentDocxFilename(pkg);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export async function downloadExamPaperOnlyDocx(
  pkg: FullAssessmentPackage,
  themeColor?: DocThemeColor,
): Promise<string> {
  const doc = buildExamPaperOnlyDocument(pkg, themeColor);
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
