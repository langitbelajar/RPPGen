import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
  type FileChild,
} from 'docx';
import type {
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  IdentitasTerkunci,
} from '../types';
import {
  buildAllMeetingsFilename,
  buildFullChapterRppmFilename,
  buildLkmOnlyFilename,
  buildSingleMeetingFilename,
  cleanItem,
  extractLkmTasks,
  extractMeetingJp,
  formatNipDisplay,
  toDisplayText,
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

const MARGIN_2CM_TWIPS = 1134; // ~2 cm
const A4_WIDTH_TWIPS = 11906;
const A4_HEIGHT_TWIPS = 16838;

function safeText(value: unknown, fallback = '-'): string {
  const cleaned = toDisplayText(value, '').replace(/\$/g, '').trim();
  return cleaned.length > 0 ? cleaned : fallback;
}

function safeCleanList(value: unknown): string[] {
  return toStringList(value);
}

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
    text: String(text ?? '').replace(/\$/g, ''),
    font: DOCX_FONT,
    size: options?.size ?? DOCX_SIZE_BODY,
    bold: options?.bold ?? false,
    italics: options?.italics ?? false,
    underline: options?.underline ? { type: UnderlineType.SINGLE } : undefined,
    color: options?.color ?? DOCX_TEXT_BLACK,
  });
}

function majorSectionBanner(title: string, theme: DocThemePalette): Paragraph {
  return new Paragraph({
    spacing: { ...DOCX_SPACING },
    shading: { type: ShadingType.CLEAR, color: 'auto', fill: theme.primary },
    children: [
      bodyRun(`  ${title}`, {
        bold: true,
        size: DOCX_SIZE_BODY,
        color: theme.textOnPrimary,
      }),
    ],
  });
}

function letterSubHeading(title: string, theme: DocThemePalette): Paragraph {
  return new Paragraph({
    spacing: { ...DOCX_SPACING },
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 6, color: theme.primary },
    },
    children: [
      bodyRun(title, {
        bold: true,
        size: DOCX_SIZE_BODY,
        color: theme.primary,
      }),
    ],
  });
}

function subHeading(title: string): Paragraph {
  return new Paragraph({
    spacing: { ...DOCX_SPACING },
    children: [bodyRun(title, { bold: true, size: DOCX_SIZE_BODY, color: DOCX_TEXT_BLACK })],
  });
}

function labeledParagraph(label: string, value: string, indentLeft = 0): Paragraph {
  return new Paragraph({
    spacing: { ...DOCX_SPACING },
    indent: indentLeft > 0 ? { left: indentLeft } : undefined,
    children: [
      bodyRun(`${label}: `, { bold: true }),
      bodyRun(value),
    ],
  });
}

function numberedParagraphs(items: string[], fallback = '-'): Paragraph[] {
  if (items.length === 0) {
    return [
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        children: [bodyRun(fallback)],
      }),
    ];
  }
  return items.map(
    (item, idx) =>
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        indent: { left: 320, hanging: 240 },
        children: [bodyRun(`${idx + 1}. `, { bold: true }), bodyRun(cleanItem(item))],
      }),
  );
}

function bulletParagraphs(
  items: string[],
  theme: DocThemePalette,
  fallback = '-',
  indentLeft = 280,
): Paragraph[] {
  if (items.length === 0) {
    return [
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        indent: { left: indentLeft },
        children: [bodyRun(fallback)],
      }),
    ];
  }
  return items.map(
    (item) =>
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        indent: { left: indentLeft, hanging: 180 },
        children: [
          bodyRun('• ', { bold: true, color: theme.primary }),
          bodyRun(cleanItem(item)),
        ],
      }),
  );
}

function bulletParagraphsInCell(items: string[], fallback = '-'): Paragraph[] {
  if (items.length === 0) {
    return [
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        children: [bodyRun(fallback)],
      }),
    ];
  }
  return items.map(
    (item) =>
      new Paragraph({
        spacing: { ...DOCX_SPACING },
        children: [
          bodyRun('• ', { bold: true }),
          bodyRun(cleanItem(item)),
        ],
      }),
  );
}

function makeTableCell(
  children: Paragraph[],
  theme: DocThemePalette,
  options?: {
    widthPct?: number;
    shading?: string;
    borderless?: boolean;
  },
): TableCell {
  return new TableCell({
    width: options?.widthPct
      ? { size: options.widthPct, type: WidthType.PERCENTAGE }
      : undefined,
    shading: options?.shading
      ? { type: ShadingType.CLEAR, color: 'auto', fill: options.shading }
      : undefined,
    borders: options?.borderless ? DOCX_NO_BORDERS : makeThemedBorders(theme),
    margins: DOCX_CELL_MARGINS,
    children,
  });
}

function resolveIdentity(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetings: GeneratedMeetingResponse[],
): IdentitasTerkunci {
  const src = rppmHeader?.identitas_terkunci ?? meetings[0]?.identitas_terkunci;
  const isAnonymous = Boolean(
    rppmHeader?.identitas_terkunci?.is_anonymous ||
      meetings[0]?.identitas_terkunci?.is_anonymous,
  );
  return {
    full_name: safeText(src?.full_name),
    nip_type: src?.nip_type === 'NIPPPK' ? 'NIPPPK' : 'NIP',
    nip: safeText(src?.nip),
    subject_area: safeText(src?.subject_area),
    school_name: safeText(src?.school_name),
    principal_name: safeText(src?.principal_name),
    principal_nip_type: src?.principal_nip_type === 'NIPPPK' ? 'NIPPPK' : 'NIP',
    principal_nip: safeText(src?.principal_nip),
    ...(isAnonymous ? { is_anonymous: true } : {}),
  };
}

function buildSignatureBlock(
  id: IdentitasTerkunci,
  tanggalDibuat: string,
  theme: DocThemePalette,
): Table {
  const principalNipFormatted = formatNipDisplay(
    id.principal_nip_type,
    id.principal_nip,
  );
  const teacherNipFormatted = formatNipDisplay(id.nip_type, id.nip);

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: DOCX_TABLE_NO_BORDERS,
    rows: [
      new TableRow({
        children: [
          makeTableCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun('Mengetahui,')],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun('Kepala Sekolah,')],
              }),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              makeSpacerParagraph(),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [
                  bodyRun(safeText(id.principal_name), {
                    bold: true,
                    underline: true,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun(principalNipFormatted)],
              }),
            ],
            theme,
            { widthPct: 50, borderless: true },
          ),
          makeTableCell(
            [
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun(safeText(tanggalDibuat))],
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
                  bodyRun(safeText(id.full_name), {
                    bold: true,
                    underline: true,
                  }),
                ],
              }),
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun(teacherNipFormatted)],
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

function buildLkmPageChildren(
  meeting: GeneratedMeetingResponse,
  options: {
    id: IdentitasTerkunci;
    babTitle: string;
    kelas: string;
    tahunAjaran: string;
    semester: string;
    meetingNum: number;
    pageBreakBefore: boolean;
    theme: DocThemePalette;
  },
): FileChild[] {
  const { theme } = options;
  const perangkat = meeting.perangkat;
  const lkm = perangkat?.lembar_kerja_murid;
  const isAnonymous = Boolean(options.id.is_anonymous);
  const subtopik = safeText(
    perangkat?.subtopik_pertemuan || perangkat?.judul_perangkat,
    options.babTitle,
  );
  const petunjukList = safeCleanList(lkm?.petunjuk_singkat);
  const tugasList = extractLkmTasks(lkm);

  return [
    new Paragraph({
      pageBreakBefore: options.pageBreakBefore,
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        bodyRun(`LAMPIRAN: LEMBAR KERJA MURID (LKM) PERTEMUAN KE-${options.meetingNum}`, {
          bold: true,
          size: DOCX_SIZE_TITLE,
          color: theme.primary,
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        bodyRun(safeText(lkm?.judul_lkm, `LKM ${subtopik}`), {
          bold: true,
          size: DOCX_SIZE_BODY,
          color: DOCX_TEXT_BLACK,
        }),
      ],
    }),
    makeSpacerParagraph(),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Nama Murid / Kelompok: ', { bold: true }),
                    bodyRun('................................................'),
                  ],
                }),
              ],
              theme,
              { widthPct: 60 },
            ),
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: isAnonymous
                    ? [
                        bodyRun('Kelas: ', { bold: true }),
                        bodyRun('........................................'),
                      ]
                    : [
                        bodyRun('Kelas / Rombel: ', { bold: true }),
                        bodyRun(safeText(options.kelas)),
                      ],
                }),
              ],
              theme,
              { widthPct: 40 },
            ),
          ],
        }),
        new TableRow({
          children: [
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Mata Pelajaran: ', { bold: true }),
                    bodyRun(safeText(options.id.subject_area)),
                  ],
                }),
              ],
              theme,
              { widthPct: 60 },
            ),
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Bab / Pertemuan: ', { bold: true }),
                    bodyRun(`${options.babTitle} (Pertemuan ${options.meetingNum})`),
                  ],
                }),
              ],
              theme,
              { widthPct: 40 },
            ),
          ],
        }),
      ],
    }),
    makeSpacerParagraph(),
    subHeading('Petunjuk Singkat untuk Murid:'),
    ...numberedParagraphs(petunjukList),
    makeSpacerParagraph(),
    subHeading('Studi Kasus Kontekstual:'),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [bodyRun(safeText(lkm?.studi_kasus_kontekstual))],
                }),
              ],
              theme,
              { widthPct: 100, shading: theme.tint },
            ),
          ],
        }),
      ],
    }),
    makeSpacerParagraph(),
    subHeading('Tugas dan Pertanyaan:'),
    ...(tugasList.length > 0
      ? tugasList.flatMap((tugas, idx) => [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 300, hanging: 240 },
            children: [
              bodyRun(`${idx + 1}. `, { bold: true }),
              bodyRun(cleanItem(tugas)),
            ],
          }),
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 260 },
            children: [
              bodyRun(
                'Jawaban: ............................................................................................................',
                { color: DOCX_TEXT_MUTED },
              ),
            ],
          }),
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 260 },
            children: [
              bodyRun(
                '..............................................................................................................................',
                { color: DOCX_TEXT_MUTED },
              ),
            ],
          }),
        ])
      : [new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('-')] })]),
    makeSpacerParagraph(),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      border: {
        top: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
      },
      alignment: AlignmentType.CENTER,
      children: [
        bodyRun(
          isAnonymous
            ? `${safeText(options.id.subject_area)} • ${options.babTitle} • Tahun Ajaran ${safeText(options.tahunAjaran)} / Semester ${safeText(options.semester)}`
            : `Disusun oleh ${safeText(options.id.full_name)} • ${safeText(options.id.school_name)} • Tahun Ajaran ${safeText(options.tahunAjaran)} / Semester ${safeText(options.semester)}`,
          {
            italics: true,
            color: DOCX_TEXT_MUTED,
          },
        ),
      ],
    }),
  ];
}

function buildMeetingSectionForFullChapter(
  meeting: GeneratedMeetingResponse,
  idx: number,
  theme: DocThemePalette,
): FileChild[] {
  const meta = meeting.metadata_sesi;
  const perangkat = meeting.perangkat;
  const meetingNum = meta?.pertemuan_ke ?? idx + 1;
  const jp = extractMeetingJp(meeting) ?? 2;
  const totalMinutes =
    typeof meta?.total_minutes === 'number' && meta.total_minutes > 0
      ? meta.total_minutes
      : jp * 40;
  const subtopik = safeText(
    perangkat?.subtopik_pertemuan || perangkat?.judul_perangkat,
    `Pertemuan ${meetingNum}`,
  );
  const pemantikList = safeCleanList(perangkat?.pertanyaan_pemantik);
  const lp = perangkat?.langkah_pembelajaran;

  const stepRows: Array<{
    tahap: string;
    durasi: string;
    prinsip?: string;
    aktivitas: string[];
    skrip: string[];
    skripLabel?: string;
  }> = [
    {
      tahap: 'Kegiatan Pendahuluan',
      durasi: `${safeText(lp?.pembukaan?.durasi_menit, '0')} menit`,
      prinsip: safeText(lp?.pembukaan?.prinsip_belajar, ''),
      aktivitas: safeCleanList(lp?.pembukaan?.aktivitas_resmi),
      skrip: safeCleanList(lp?.pembukaan?.skrip_aksi_guru),
    },
    {
      tahap: 'Kegiatan Inti — Memahami',
      durasi: `${safeText(lp?.inti_memahami?.durasi_menit, '0')} menit`,
      prinsip: safeText(lp?.inti_memahami?.prinsip_belajar, ''),
      aktivitas: safeCleanList(lp?.inti_memahami?.aktivitas_resmi),
      skrip: safeCleanList(lp?.inti_memahami?.skrip_aksi_guru),
    },
    {
      tahap: 'Kegiatan Inti — Mengaplikasi',
      durasi: `${safeText(lp?.inti_mengaplikasi?.durasi_menit, '0')} menit`,
      prinsip: safeText(lp?.inti_mengaplikasi?.prinsip_belajar, ''),
      aktivitas: safeCleanList(lp?.inti_mengaplikasi?.aktivitas_resmi),
      skrip: safeCleanList(lp?.inti_mengaplikasi?.skrip_aksi_guru),
    },
    {
      tahap: 'Kegiatan Penutup — Merefleksi',
      durasi: `${safeText(lp?.penutup_merefleksi?.durasi_menit, '0')} menit`,
      aktivitas: safeCleanList(lp?.penutup_merefleksi?.aktivitas_resmi),
      skrip: safeCleanList(lp?.penutup_merefleksi?.pertanyaan_refleksi_murid),
      skripLabel: 'Pertanyaan Refleksi Murid:',
    },
  ];

  const dif = perangkat?.diferensiasi_pembelajaran;
  const difRows: Array<[string, string]> = [
    ['Pendampingan (Scaffolding)', safeText(dif?.pendampingan)],
    ['Reguler (Sesuai Target)', safeText(dif?.reguler)],
    ['Pengayaan (Tantangan HOTS)', safeText(dif?.pengayaan)],
  ];

  const ceklisItems = Array.isArray(perangkat?.asesmen?.ceklis_observasi_cepat)
    ? perangkat.asesmen.ceklis_observasi_cepat
    : [];

  const miskonsepsiItems = toStringList(perangkat?.antisipasi_miskonsepsi);

  return [
    makeSpacerParagraph(),
    // Subjudul Pertemuan berlatar lembut sesuai warna tema
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      shading: { type: ShadingType.CLEAR, color: 'auto', fill: theme.tint },
      border: {
        left: { style: BorderStyle.SINGLE, size: 18, color: theme.primary },
      },
      children: [
        bodyRun(
          `  PERTEMUAN ${meetingNum} (${jp} JP: ${totalMinutes} MENIT) — Topik: ${subtopik}`,
          {
            bold: true,
            color: theme.primary,
          },
        ),
      ],
    }),

    // Pertanyaan Pemantik
    subHeading('Pertanyaan Pemantik:'),
    ...numberedParagraphs(pemantikList),

    makeSpacerParagraph(),
    // Tabel Langkah Pembelajaran (3 kolom)
    subHeading(`Alur Langkah Pembelajaran Pertemuan ${meetingNum}:`),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: [
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Tahap & Menit', {
                      bold: true,
                      color: theme.textOnPrimary,
                    }),
                  ],
                }),
              ],
              theme,
              { widthPct: 22, shading: theme.primary },
            ),
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Aktivitas Pembelajaran Resmi', {
                      bold: true,
                      color: theme.textOnPrimary,
                    }),
                  ],
                }),
              ],
              theme,
              { widthPct: 42, shading: theme.primary },
            ),
            makeTableCell(
              [
                new Paragraph({
                  spacing: { ...DOCX_SPACING },
                  children: [
                    bodyRun('Panduan / Skrip Aksi Guru', {
                      bold: true,
                      color: theme.textOnPrimary,
                    }),
                  ],
                }),
              ],
              theme,
              { widthPct: 36, shading: theme.primary },
            ),
          ],
        }),
        ...stepRows.map((row) => {
          const tahapParagraphs: Paragraph[] = [
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(row.tahap, { bold: true })],
            }),
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              children: [bodyRun(row.durasi, { color: DOCX_TEXT_MUTED })],
            }),
          ];
          if (row.prinsip && row.prinsip !== '-') {
            tahapParagraphs.push(
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [
                  bodyRun(`Prinsip: ${row.prinsip}`, {
                    italics: true,
                    color: theme.primary,
                  }),
                ],
              }),
            );
          }

          const skripParagraphs: Paragraph[] = [];
          if (row.skripLabel) {
            skripParagraphs.push(
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                children: [bodyRun(row.skripLabel, { bold: true })],
              }),
            );
          }
          skripParagraphs.push(...bulletParagraphsInCell(row.skrip));

          return new TableRow({
            children: [
              makeTableCell(tahapParagraphs, theme, { widthPct: 22 }),
              makeTableCell(bulletParagraphsInCell(row.aktivitas), theme, { widthPct: 42 }),
              makeTableCell(skripParagraphs, theme, { widthPct: 36 }),
            ],
          });
        }),
      ],
    }),

    makeSpacerParagraph(),
    // Diferensiasi Pembelajaran Pertemuan [i] (2 kolom)
    subHeading(`Diferensiasi Pembelajaran Pertemuan ${meetingNum}:`),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: difRows.map(
        ([label, desc]) =>
          new TableRow({
            children: [
              makeTableCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(label, { bold: true })],
                  }),
                ],
                theme,
                { widthPct: 28, shading: theme.tint },
              ),
              makeTableCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(desc)],
                  }),
                ],
                theme,
                { widthPct: 72 },
              ),
            ],
          }),
      ),
    }),

    makeSpacerParagraph(),
    // Ceklis Observasi Cepat Pertemuan [i] (4 kolom)
    subHeading(`Ceklis Observasi Cepat Pertemuan ${meetingNum}:`),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          tableHeader: true,
          children: ['Indikator', 'Mulai Berkembang', 'Cakap', 'Mahir'].map(
            (heading) =>
              makeTableCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [
                      bodyRun(heading, {
                        bold: true,
                        color: theme.textOnPrimary,
                      }),
                    ],
                  }),
                ],
                theme,
                { widthPct: 25, shading: theme.primary },
              ),
          ),
        }),
        ...(ceklisItems.length > 0
          ? ceklisItems.map(
              (item) =>
                new TableRow({
                  children: [
                    makeTableCell(
                      [
                        new Paragraph({
                          spacing: { ...DOCX_SPACING },
                          children: [bodyRun(safeText(item?.indikator), { bold: true })],
                        }),
                      ],
                      theme,
                      { widthPct: 25 },
                    ),
                    makeTableCell(
                      [
                        new Paragraph({
                          spacing: { ...DOCX_SPACING },
                          children: [bodyRun(safeText(item?.mulai_berkembang))],
                        }),
                      ],
                      theme,
                      { widthPct: 25 },
                    ),
                    makeTableCell(
                      [
                        new Paragraph({
                          spacing: { ...DOCX_SPACING },
                          children: [bodyRun(safeText(item?.cakap))],
                        }),
                      ],
                      theme,
                      { widthPct: 25 },
                    ),
                    makeTableCell(
                      [
                        new Paragraph({
                          spacing: { ...DOCX_SPACING },
                          children: [bodyRun(safeText(item?.mahir))],
                        }),
                      ],
                      theme,
                      { widthPct: 25 },
                    ),
                  ],
                }),
            )
          : [
              new TableRow({
                children: [
                  makeTableCell([new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('-')] })], theme),
                  makeTableCell([new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('-')] })], theme),
                  makeTableCell([new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('-')] })], theme),
                  makeTableCell([new Paragraph({ spacing: { ...DOCX_SPACING }, children: [bodyRun('-')] })], theme),
                ],
              }),
            ]),
      ],
    }),

    makeSpacerParagraph(),
    // Antisipasi Miskonsepsi & Skenario Cadangan (Plan B)
    subHeading(
      `Antisipasi Miskonsepsi & Skenario Cadangan (Plan B) Pertemuan ${meetingNum}:`,
    ),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [bodyRun('Antisipasi Miskonsepsi Murid:', { bold: true })],
    }),
    ...bulletParagraphs(
      miskonsepsiItems,
      theme,
      'Guru memantau pemahaman konsep inti murid dan segera meluruskan kekeliruan yang muncul saat diskusi kelas.',
    ),
    labeledParagraph(
      'Skenario Cadangan (Plan B Darurat)',
      safeText(perangkat?.plan_b_darurat),
    ),
  ];
}

export function buildFullChapterRppmDocument(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  const safeMeetings = Array.isArray(meetingsArray) ? meetingsArray : [];
  const id = resolveIdentity(rppmHeader, safeMeetings);
  const metaBab = rppmHeader?.metadata_bab;
  const kerangka = rppmHeader?.kerangka_bab;
  const firstMeta = safeMeetings[0]?.metadata_sesi;

  const babTitle = safeText(
    metaBab?.bab || firstMeta?.bab || safeMeetings[0]?.perangkat?.judul_perangkat,
    '-',
  );
  const kelas = safeText(metaBab?.kelas || firstMeta?.kelas, '-');
  const fase = safeText(metaBab?.fase, 'D');
  const semester = safeText(
    metaBab?.semester || rppmHeader?.app_settings?.active_semester || firstMeta?.semester,
    '-',
  );
  const tahunAjaran = safeText(
    metaBab?.tahun_ajaran ||
      rppmHeader?.app_settings?.academic_year ||
      firstMeta?.tahun_ajaran,
    '-',
  );
  const tanggalDibuat = safeText(
    metaBab?.tanggal_dibuat || firstMeta?.tanggal_dibuat,
    '-',
  );
  const alokasiRingkas = safeText(
    metaBab?.alokasi_waktu_ringkas,
    `${safeMeetings.length} pertemuan`,
  );
  const rincianJp = safeText(metaBab?.rincian_jp, '');
  const alokasiGabungan =
    rincianJp && rincianJp !== '-'
      ? `${alokasiRingkas} (${rincianJp})`
      : alokasiRingkas;
  const teacherNipFormatted = formatNipDisplay(id.nip_type, id.nip);

  const children: FileChild[] = [];

  // KOP JUDUL DOKUMEN (hanya 1 kali di halaman pertama)
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { ...DOCX_SPACING },
      children: [
        bodyRun('RENCANA PELAKSANAAN PEMBELAJARAN MENDALAM (RPPM)', {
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
        bodyRun(
          `MATA PELAJARAN: ${safeText(id.subject_area).toUpperCase()} | ${babTitle.toUpperCase()}`,
          {
            bold: true,
            size: DOCX_SIZE_BODY,
            color: DOCX_TEXT_BLACK,
          },
        ),
      ],
    }),
    makeSpacerParagraph(),
  );

  // =========================================================
  // BAGIAN I. IDENTIFIKASI
  // =========================================================
  children.push(majorSectionBanner('BAGIAN I. IDENTIFIKASI', theme));
  children.push(makeSpacerParagraph());

  // A. IDENTITAS RPPM
  const isAnonymous = Boolean(id.is_anonymous);
  const kelasAnonymous = metaBab?.grade_level
    ? `Kelas ${metaBab.grade_level}`
    : kelas;
  children.push(letterSubHeading('A. IDENTITAS RPPM', theme));
  const identityRows: Array<[string, string]> = isAnonymous
    ? [
        ['Mata Pelajaran', safeText(id.subject_area)],
        [
          'Kelas / Fase / Semester',
          `${kelasAnonymous} / Fase ${fase} / Semester ${semester}`,
        ],
        ['Alokasi Waktu', alokasiGabungan],
        ['Tahun Ajaran', tahunAjaran],
      ]
    : [
        ['Nama Sekolah', safeText(id.school_name)],
        ['Nama Penyusun', `${safeText(id.full_name)} (${teacherNipFormatted})`],
        ['Mata Pelajaran', safeText(id.subject_area)],
        [
          'Kelas / Rombel / Fase / Semester',
          `${kelas} / Fase ${fase} / Semester ${semester}`,
        ],
        ['Alokasi Waktu', alokasiGabungan],
        ['Tahun Ajaran', tahunAjaran],
      ];

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: identityRows.map(
        ([label, value]) =>
          new TableRow({
            children: [
              makeTableCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(label, { bold: true })],
                  }),
                ],
                theme,
                { widthPct: 34, shading: theme.tint },
              ),
              makeTableCell(
                [
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    children: [bodyRun(value)],
                  }),
                ],
                theme,
                { widthPct: 66 },
              ),
            ],
          }),
      ),
    }),
  );

  // B. IDENTIFIKASI KESIAPAN MURID
  const kesiapan = kerangka?.identifikasi_kesiapan_murid;
  children.push(
    makeSpacerParagraph(),
    letterSubHeading('B. IDENTIFIKASI KESIAPAN MURID', theme),
    labeledParagraph('Pengetahuan Awal', safeText(kesiapan?.pengetahuan_awal)),
    labeledParagraph('Minat', safeText(kesiapan?.minat)),
    labeledParagraph('Latar Belakang', safeText(kesiapan?.latar_belakang)),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [bodyRun('Kebutuhan Belajar Murid:', { bold: true })],
    }),
    labeledParagraph(
      'Visual',
      safeText(kesiapan?.kebutuhan_belajar?.visual),
      260,
    ),
    labeledParagraph(
      'Auditori',
      safeText(kesiapan?.kebutuhan_belajar?.auditori),
      260,
    ),
    labeledParagraph(
      'Kinestetik',
      safeText(kesiapan?.kebutuhan_belajar?.kinestetik),
      260,
    ),
  );

  // C. KARAKTERISTIK MATERI PELAJARAN
  const karakteristik = kerangka?.karakteristik_materi;
  const nilaiKarakter = Array.isArray(karakteristik?.integrasi_nilai_karakter)
    ? karakteristik.integrasi_nilai_karakter
    : [];

  children.push(
    makeSpacerParagraph(),
    letterSubHeading('C. KARAKTERISTIK MATERI PELAJARAN', theme),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [bodyRun('Jenis Pengetahuan:', { bold: true })],
    }),
    labeledParagraph(
      'Konseptual',
      safeText(karakteristik?.jenis_pengetahuan?.konseptual),
      260,
    ),
    labeledParagraph(
      'Prosedural',
      safeText(karakteristik?.jenis_pengetahuan?.prosedural),
      260,
    ),
    labeledParagraph(
      'Relevansi dengan Kehidupan Nyata Murid',
      safeText(karakteristik?.relevansi_kehidupan_nyata),
    ),
    labeledParagraph('Tingkat Kesulitan', safeText(karakteristik?.tingkat_kesulitan)),
    labeledParagraph('Struktur Materi', safeText(karakteristik?.struktur_materi)),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [bodyRun('Integrasi Nilai & Karakter:', { bold: true })],
    }),
    ...(nilaiKarakter.length > 0
      ? nilaiKarakter.map(
          (item) =>
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 280, hanging: 180 },
              children: [
                bodyRun('• ', { bold: true, color: theme.primary }),
                bodyRun(`${safeText(item?.nilai)}: `, { bold: true }),
                bodyRun(safeText(item?.deskripsi)),
              ],
            }),
        )
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 280 },
            children: [bodyRun('-')],
          }),
        ]),
  );

  // D. DIMENSI PROFIL LULUSAN
  const dimensiList = Array.isArray(kerangka?.dimensi_profil_lulusan)
    ? kerangka.dimensi_profil_lulusan
    : [];

  children.push(
    makeSpacerParagraph(),
    letterSubHeading('D. DIMENSI PROFIL LULUSAN', theme),
    ...(dimensiList.length > 0
      ? dimensiList.map((item, idx) => {
          if (typeof item === 'string') {
            return new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 320, hanging: 240 },
              children: [
                bodyRun(`${idx + 1}. `, { bold: true }),
                bodyRun(cleanItem(item)),
              ],
            });
          }
          const dimName = safeText(item?.dimensi, '');
          const dimDesc = safeText(item?.deskripsi, '');
          return new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 320, hanging: 240 },
            children: [
              bodyRun(`${idx + 1}. `, { bold: true }),
              ...(dimName && dimName !== '-'
                ? [bodyRun(`${cleanItem(dimName)}: `, { bold: true })]
                : []),
              bodyRun(dimDesc && dimDesc !== '-' ? cleanItem(dimDesc) : '-'),
            ],
          });
        })
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),
  );

  // =========================================================
  // BAGIAN II. DESAIN PEMBELAJARAN
  // =========================================================
  children.push(
    makeSpacerParagraph(),
    majorSectionBanner('BAGIAN II. DESAIN PEMBELAJARAN', theme),
    makeSpacerParagraph(),
  );

  // A. CAPAIAN PEMBELAJARAN (CP)
  const cpLines = safeText(kerangka?.cp_fokus_bab || metaBab?.cp_text)
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
  children.push(
    letterSubHeading('A. CAPAIAN PEMBELAJARAN (CP)', theme),
    ...(cpLines.length > 0
      ? cpLines.map((line) => {
          const colonIdx = line.indexOf(':');
          const runs: TextRun[] =
            colonIdx > 0 && colonIdx <= 42
              ? [
                  bodyRun(`${line.slice(0, colonIdx + 1)} `, { bold: true }),
                  bodyRun(line.slice(colonIdx + 1).trim()),
                ]
              : [bodyRun(line)];
          return new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: runs,
          });
        })
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),
  );

  // B. LINTAS DISIPLIN ILMU
  const lintasList = Array.isArray(kerangka?.lintas_disiplin_ilmu)
    ? kerangka.lintas_disiplin_ilmu
    : [];
  children.push(
    makeSpacerParagraph(),
    letterSubHeading('B. LINTAS DISIPLIN ILMU', theme),
    ...(lintasList.length > 0
      ? lintasList.map((item) => {
          if (typeof item === 'string') {
            return new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 280, hanging: 180 },
              children: [
                bodyRun('• ', { bold: true, color: theme.primary }),
                bodyRun(cleanItem(item)),
              ],
            });
          }
          return new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 280, hanging: 180 },
            children: [
              bodyRun('• ', { bold: true, color: theme.primary }),
              bodyRun(`${safeText(item?.mata_pelajaran)}: `, { bold: true }),
              bodyRun(safeText(item?.keterkaitan)),
            ],
          });
        })
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),
  );

  // C. TUJUAN PEMBELAJARAN
  const rencanaPertemuan = Array.isArray(kerangka?.rencana_pertemuan)
    ? kerangka.rencana_pertemuan
    : [];
  const tpParagraphs: Paragraph[] =
    rencanaPertemuan.length > 0
      ? rencanaPertemuan.map(
          (rp, idx) =>
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 320, hanging: 240 },
              children: [
                bodyRun(
                  `Pertemuan ${rp.pertemuan_ke ?? idx + 1} (${rp.alokasi_jp ?? 2} JP): `,
                  { bold: true },
                ),
                bodyRun(
                  cleanItem(rp.tujuan_pembelajaran || rp.topik_pertemuan || '-'),
                ),
              ],
            }),
        )
      : safeMeetings.map((m, idx) => {
          const num = m.metadata_sesi?.pertemuan_ke ?? idx + 1;
          const jp = extractMeetingJp(m) ?? 2;
          const tpText = safeCleanList(m.perangkat?.tujuan_pembelajaran).join('; ') || '-';
          return new Paragraph({
            spacing: { ...DOCX_SPACING },
            indent: { left: 320, hanging: 240 },
            children: [
              bodyRun(`Pertemuan ${num} (${jp} JP): `, { bold: true }),
              bodyRun(tpText),
            ],
          });
        });

  children.push(
    makeSpacerParagraph(),
    letterSubHeading('C. TUJUAN PEMBELAJARAN', theme),
    ...(tpParagraphs.length > 0
      ? tpParagraphs
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),
  );

  // D. TOPIK PEMBELAJARAN KONTEKSTUAL
  children.push(
    makeSpacerParagraph(),
    letterSubHeading('D. TOPIK PEMBELAJARAN KONTEKSTUAL', theme),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      children: [bodyRun(safeText(kerangka?.topik_pembelajaran_kontekstual))],
    }),
  );

  // E. KERANGKA PEMBELAJARAN
  const kp = kerangka?.kerangka_pembelajaran;
  const pp = kp?.praktik_pedagogis;
  const km = kp?.kemitraan_pembelajaran;
  const lb = kp?.lingkungan_belajar;
  const digitalList = safeCleanList(kp?.pemanfaatan_digital);

  children.push(
    makeSpacerParagraph(),
    letterSubHeading('E. KERANGKA PEMBELAJARAN', theme),
    subHeading('1. Praktik Pedagogis'),
    labeledParagraph('Model Pembelajaran', safeText(pp?.model_pembelajaran), 220),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      indent: { left: 220 },
      children: [bodyRun('Pendekatan Deep Learning:', { bold: true })],
    }),
    labeledParagraph(
      'Mindful (Berkesadaran)',
      safeText(pp?.pendekatan_deep_learning?.mindful),
      420,
    ),
    labeledParagraph(
      'Meaningful (Bermakna)',
      safeText(pp?.pendekatan_deep_learning?.meaningful),
      420,
    ),
    labeledParagraph(
      'Joyful (Menggembirakan)',
      safeText(pp?.pendekatan_deep_learning?.joyful),
      420,
    ),
    labeledParagraph('Metode Pembelajaran', safeText(pp?.metode_pembelajaran), 220),
    new Paragraph({
      spacing: { ...DOCX_SPACING },
      indent: { left: 220 },
      children: [bodyRun('Strategi Pembelajaran Berdiferensiasi:', { bold: true })],
    }),
    labeledParagraph('Konten', safeText(pp?.strategi_diferensiasi?.konten), 420),
    labeledParagraph('Proses', safeText(pp?.strategi_diferensiasi?.proses), 420),
    labeledParagraph('Produk', safeText(pp?.strategi_diferensiasi?.produk), 420),

    makeSpacerParagraph(),
    subHeading('2. Kemitraan Pembelajaran'),
    labeledParagraph('Lingkungan Sekolah', safeText(km?.lingkungan_sekolah), 220),
    labeledParagraph(
      'Lingkungan Luar Sekolah / Masyarakat',
      safeText(km?.lingkungan_masyarakat),
      220,
    ),
    labeledParagraph('Mitra Pendukung', safeText(km?.mitra_pendukung), 220),

    makeSpacerParagraph(),
    subHeading('3. Lingkungan Belajar'),
    labeledParagraph('Ruang Fisik', safeText(lb?.ruang_fisik), 220),
    labeledParagraph(
      'Ruang Virtual / Luring',
      safeText(lb?.ruang_virtual_atau_luring),
      220,
    ),
    labeledParagraph('Budaya Belajar', safeText(lb?.budaya_belajar), 220),

    makeSpacerParagraph(),
    subHeading('4. Pemanfaatan Digital / Media Alternatif'),
    ...bulletParagraphs(digitalList, theme, '-', 300),
  );

  // =========================================================
  // BAGIAN III. LANGKAH-LANGKAH PEMBELAJARAN BERDIFERENSIASI
  // =========================================================
  children.push(
    makeSpacerParagraph(),
    majorSectionBanner(
      'BAGIAN III. LANGKAH-LANGKAH PEMBELAJARAN BERDIFERENSIASI',
      theme,
    ),
  );

  safeMeetings.forEach((meeting, idx) => {
    children.push(...buildMeetingSectionForFullChapter(meeting, idx, theme));
  });

  // =========================================================
  // BAGIAN IV. ASESMEN PEMBELAJARAN (1 BAB)
  // =========================================================
  const asesmenBab = kerangka?.asesmen_bab;
  const diagnostikList = safeCleanList(asesmenBab?.diagnostik);
  const formatifList = safeCleanList(asesmenBab?.formatif);
  const pgList = Array.isArray(asesmenBab?.soal_pilihan_ganda)
    ? asesmenBab.soal_pilihan_ganda
    : [];
  const uraianList = Array.isArray(asesmenBab?.soal_uraian)
    ? asesmenBab.soal_uraian
    : [];

  children.push(
    makeSpacerParagraph(),
    majorSectionBanner('BAGIAN IV. ASESMEN PEMBELAJARAN (1 BAB)', theme),
    makeSpacerParagraph(),
    letterSubHeading('A. Asesmen Diagnostik (Awal Bab)', theme),
    ...bulletParagraphs(diagnostikList, theme),

    makeSpacerParagraph(),
    letterSubHeading('B. Asesmen Formatif (Proses)', theme),
    ...bulletParagraphs(formatifList, theme),

    makeSpacerParagraph(),
    letterSubHeading('C. Asesmen Sumatif (Akhir Bab)', theme),
    subHeading('1. Penilaian Non-Tes (Produk/Proyek & Praktik/Kinerja)'),
    labeledParagraph(
      'Produk / Proyek',
      safeText(asesmenBab?.sumatif_non_tes?.produk_atau_proyek),
      220,
    ),
    labeledParagraph(
      'Praktik / Kinerja',
      safeText(asesmenBab?.sumatif_non_tes?.praktik_atau_kinerja),
      220,
    ),

    makeSpacerParagraph(),
    subHeading('2. Contoh Tes Tertulis — Soal Pilihan Ganda'),
    ...(pgList.length > 0
      ? pgList.flatMap((soal, idx) => {
          const opsi = soal?.opsi ?? {};
          const optionKeys = ['A', 'B', 'C', 'D'] as const;
          return [
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 300, hanging: 240 },
              children: [
                bodyRun(`${idx + 1}. `, { bold: true }),
                bodyRun(cleanItem(soal?.pertanyaan || '-')),
              ],
            }),
            ...optionKeys
              .filter((k) => Boolean(opsi[k]))
              .map(
                (k) =>
                  new Paragraph({
                    spacing: { ...DOCX_SPACING },
                    indent: { left: 460, hanging: 220 },
                    children: [
                      bodyRun(`${k}. `, { bold: true }),
                      bodyRun(cleanItem(opsi[k])),
                    ],
                  }),
              ),
          ];
        })
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),

    makeSpacerParagraph(),
    subHeading('3. Contoh Tes Tertulis — Soal Uraian / Esai'),
    ...(uraianList.length > 0
      ? uraianList.map(
          (soal, idx) =>
            new Paragraph({
              spacing: { ...DOCX_SPACING },
              indent: { left: 300, hanging: 240 },
              children: [
                bodyRun(`${idx + 1}. `, { bold: true }),
                bodyRun(cleanItem(soal?.pertanyaan || '-')),
              ],
            }),
        )
      : [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('-')],
          }),
        ]),

    makeSpacerParagraph(),
    subHeading('4. Kunci Jawaban & Pedoman Penskoran'),
    ...(pgList.length > 0
      ? [
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('Kunci Jawaban Pilihan Ganda:', { bold: true })],
          }),
          ...pgList.map(
            (soal, idx) =>
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                indent: { left: 300, hanging: 240 },
                children: [
                  bodyRun(`${idx + 1}. `, { bold: true }),
                  bodyRun(`Jawaban: ${safeText(soal?.kunci)}`, {
                    bold: true,
                    color: theme.primary,
                  }),
                  ...(soal?.pembahasan
                    ? [
                        bodyRun(` — ${cleanItem(soal.pembahasan)}`, {
                          color: DOCX_TEXT_MUTED,
                        }),
                      ]
                    : []),
                ],
              }),
          ),
        ]
      : []),
    ...(uraianList.length > 0
      ? [
          makeSpacerParagraph(),
          new Paragraph({
            spacing: { ...DOCX_SPACING },
            children: [bodyRun('Pedoman Penskoran Uraian:', { bold: true })],
          }),
          ...uraianList.map(
            (soal, idx) =>
              new Paragraph({
                spacing: { ...DOCX_SPACING },
                indent: { left: 300, hanging: 240 },
                children: [
                  bodyRun(`${idx + 1}. `, { bold: true }),
                  bodyRun(cleanItem(soal?.pedoman_penskoran || '-')),
                ],
              }),
          ),
        ]
      : []),
  );

  // =========================================================
  // BLOK TANDA TANGAN TUNGGAL (1 KALI DI AKHIR RPPM BAB) — NON-ANONIM
  // =========================================================
  if (!isAnonymous) {
    children.push(
      makeSpacerParagraph(),
      makeSpacerParagraph(),
      buildSignatureBlock(id, tanggalDibuat, theme),
    );
  }

  // =========================================================
  // LAMPIRAN: LEMBAR KERJA MURID (LKM) PERTEMUAN 1 s.d. N
  // =========================================================
  safeMeetings.forEach((meeting, idx) => {
    const meetingNum = meeting.metadata_sesi?.pertemuan_ke ?? idx + 1;
    children.push(
      ...buildLkmPageChildren(meeting, {
        id,
        babTitle,
        kelas,
        tahunAjaran,
        semester,
        meetingNum,
        pageBreakBefore: true,
        theme,
      }),
    );
  });

  return wrapInA4Document(children);
}

export function buildLkmOnlyDocument(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  const safeMeetings = Array.isArray(meetingsArray) ? meetingsArray : [];
  const id = resolveIdentity(rppmHeader, safeMeetings);
  const metaBab = rppmHeader?.metadata_bab;
  const firstMeta = safeMeetings[0]?.metadata_sesi;

  const babTitle = safeText(
    metaBab?.bab || firstMeta?.bab || safeMeetings[0]?.perangkat?.judul_perangkat,
    '-',
  );
  const kelas = safeText(metaBab?.kelas || firstMeta?.kelas, '-');
  const semester = safeText(
    metaBab?.semester || rppmHeader?.app_settings?.active_semester || firstMeta?.semester,
    '-',
  );
  const tahunAjaran = safeText(
    metaBab?.tahun_ajaran ||
      rppmHeader?.app_settings?.academic_year ||
      firstMeta?.tahun_ajaran,
    '-',
  );

  const children: FileChild[] = [];
  safeMeetings.forEach((meeting, idx) => {
    const meetingNum = meeting.metadata_sesi?.pertemuan_ke ?? idx + 1;
    children.push(
      ...buildLkmPageChildren(meeting, {
        id,
        babTitle,
        kelas,
        tahunAjaran,
        semester,
        meetingNum,
        pageBreakBefore: idx > 0,
        theme,
      }),
    );
  });

  return wrapInA4Document(children);
}

/* =========================================================
 * LEGACY SINGLE/MULTI MEETING DOCUMENT BUILDERS (COMPAT)
 * ========================================================= */

export function buildSingleMeetingDocument(
  meetingData: GeneratedMeetingResponse,
  fallbackIndex = 1,
  themeColor?: DocThemeColor,
): Document {
  const theme = getDocThemePalette(themeColor);
  const meta = meetingData.metadata_sesi;
  const id = resolveIdentity(null, [meetingData]);
  const babTitle = safeText(meta?.bab || meetingData.perangkat?.judul_perangkat);
  const kelas = safeText(meta?.kelas);
  const tahunAjaran = safeText(meta?.tahun_ajaran);
  const semester = safeText(meta?.semester);
  const meetingNum = meta?.pertemuan_ke ?? fallbackIndex;

  const children: FileChild[] = [
    ...buildMeetingSectionForFullChapter(meetingData, meetingNum - 1, theme),
    ...(id.is_anonymous
      ? []
      : [
          makeSpacerParagraph(),
          makeSpacerParagraph(),
          buildSignatureBlock(id, safeText(meta?.tanggal_dibuat), theme),
        ]),
    ...buildLkmPageChildren(meetingData, {
      id,
      babTitle,
      kelas,
      tahunAjaran,
      semester,
      meetingNum,
      pageBreakBefore: true,
      theme,
    }),
  ];

  return wrapInA4Document(children);
}

export function buildAllMeetingsDocument(
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Document {
  return buildFullChapterRppmDocument(null, meetingsArray, themeColor);
}

function wrapInA4Document(children: FileChild[]): Document {
  return new Document({
    styles: DOCX_DEFAULT_STYLES,
    sections: [
      {
        properties: {
          page: {
            size: {
              width: A4_WIDTH_TWIPS,
              height: A4_HEIGHT_TWIPS,
            },
            margin: {
              top: MARGIN_2CM_TWIPS,
              right: MARGIN_2CM_TWIPS,
              bottom: MARGIN_2CM_TWIPS,
              left: MARGIN_2CM_TWIPS,
            },
          },
        },
        children,
      },
    ],
  });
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

export async function downloadFullChapterRppmDocx(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Promise<string> {
  if (!meetingsArray || meetingsArray.length === 0) {
    throw new Error('Belum ada perangkat RPPM yang dapat diunduh.');
  }
  const doc = buildFullChapterRppmDocument(rppmHeader, meetingsArray, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildFullChapterRppmFilename(rppmHeader, meetingsArray);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export async function downloadLkmOnlyDocx(
  rppmHeader: GenerateRppmHeaderResponse | null | undefined,
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Promise<string> {
  if (!meetingsArray || meetingsArray.length === 0) {
    throw new Error('Belum ada Lampiran LKM yang dapat diunduh.');
  }
  const doc = buildLkmOnlyDocument(rppmHeader, meetingsArray, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildLkmOnlyFilename(rppmHeader, meetingsArray);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export async function downloadSingleMeetingDocx(
  meetingData: GeneratedMeetingResponse,
  fallbackIndex = 1,
  themeColor?: DocThemeColor,
): Promise<string> {
  const doc = buildSingleMeetingDocument(meetingData, fallbackIndex, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildSingleMeetingFilename(meetingData, fallbackIndex);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}

export async function downloadAllMeetingsDocx(
  meetingsArray: GeneratedMeetingResponse[],
  themeColor?: DocThemeColor,
): Promise<string> {
  if (!meetingsArray || meetingsArray.length === 0) {
    throw new Error('Belum ada perangkat RPPM yang dapat diunduh.');
  }
  const doc = buildAllMeetingsDocument(meetingsArray, themeColor);
  const blob = await Packer.toBlob(doc);
  const filename = buildAllMeetingsFilename(meetingsArray);
  triggerBrowserBlobDownload(blob, filename);
  return filename;
}
