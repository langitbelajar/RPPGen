import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import * as XLSX from 'xlsx';
import { Packer } from 'docx';
import {
  buildAnnualWorkbook,
  buildAnnualWordDocument,
} from './AnnualExportBuilder';
import {
  buildAnnualExcelFilename,
  buildAnnualWordFilename,
  computeAnnualTotals,
  getWeeksArray,
  stripLatexDollar,
} from './helpers';
import type { GenerateAnnualPlanResponse } from '../types';

function makeSampleAnnualPlan(): GenerateAnnualPlanResponse {
  return {
    success: true,
    identitas_terkunci: {
      full_name: 'Siti Rahmawati, S.Pd.',
      nip_type: 'NIPPPK',
      nip: '199205142022212008',
      subject_area: 'Matematika',
      school_name: 'SMP Negeri 1 Nusantara',
      principal_name: 'Drs. Hendra Wijaya, M.Pd.',
      principal_nip_type: 'NIP',
      principal_nip: '196904101995121003',
    },
    app_settings: {
      active_semester: 'Ganjil',
      academic_year: '2026/2027',
    },
    metadata_tahunan: {
      kelas: 'Kelas 8 (Fase D)',
      grade_level: 8,
      tahun_ajaran: '2026/2027',
      semester_aktif: 'Ganjil',
      jp_per_minggu: 5,
      pekan_efektif_ganjil: 18,
      pekan_efektif_genap: 16,
      total_jp_ganjil: 90,
      total_jp_genap: 80,
      total_jp_tahun: 170,
      tanggal_dibuat: '15 Juli 2026',
    },
    dokumen: {
      cp_per_semester: {
        ganjil: 'Murid dapat menyelesaikan pola bilangan dan SPLDV dengan rumus $ax + by = c$.',
        genap: 'Murid dapat membuktikan Teorema Pythagoras $a^2 + b^2 = c^2$ dalam konteks nyata.',
      },
      pemetaan_atp: [
        {
          kode_tp: '8.1',
          semester: 'Ganjil',
          bab: 'Pola Bilangan',
          elemen: 'Aljabar',
          tujuan_pembelajaran: '1. Murid mampu menentukan suku ke-n pola bilangan $U_n$.',
          materi_pokok: 'Barisan dan konfigurasi objek',
          alokasi_jp: 15,
          dimensi_profil_lulusan: ['Penalaran Kritis', 'Kreativitas'],
        },
        {
          kode_tp: '8.2',
          semester: 'Ganjil',
          bab: 'SPLDV',
          elemen: 'Aljabar',
          tujuan_pembelajaran: 'Murid mampu memecahkan masalah kontekstual SPLDV.',
          materi_pokok: 'Eliminasi dan substitusi',
          alokasi_jp: 20,
          dimensi_profil_lulusan: ['Penalaran Kritis', 'Kolaborasi'],
        },
        {
          kode_tp: '8.3',
          semester: 'Genap',
          bab: 'Teorema Pythagoras',
          elemen: 'Geometri',
          tujuan_pembelajaran: 'Murid mampu menerapkan Teorema Pythagoras.',
          materi_pokok: 'Segitiga siku-siku dan tripel Pythagoras',
          alokasi_jp: 25,
          dimensi_profil_lulusan: ['Penalaran Kritis'],
        },
      ],
      prota: [
        {
          semester: 'Ganjil',
          bab: 'Bab 1: Pola Bilangan',
          kode_tp_terkait: '8.1',
          ringkasan_materi: 'Mengidentifikasi pola bilangan dan konfigurasi objek',
          alokasi_jp: 15,
          keterangan: 'Juli - Agustus',
        },
        {
          semester: 'Ganjil',
          bab: 'Bab 2: SPLDV',
          kode_tp_terkait: '8.2',
          ringkasan_materi: 'Penyelesaian SPLDV metode grafik, substitusi, eliminasi',
          alokasi_jp: 20,
          keterangan: 'September - Oktober',
        },
        {
          semester: 'Genap',
          bab: 'Bab 3: Teorema Pythagoras',
          kode_tp_terkait: '8.3',
          ringkasan_materi: 'Pembuktian dan aplikasi segitiga siku-siku',
          alokasi_jp: 25,
          keterangan: 'Januari - Februari',
        },
      ],
      promes_ganjil: {
        bulan: ['Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'],
        baris: [
          {
            bab_atau_kegiatan: 'Bab 1: Pola Bilangan',
            kode_tp: '8.1',
            alokasi_jp: 15,
            distribusi_bulan: {
              juli: [0, 0, 5, 5], // lowercase key to test case-insensitive lookup
              Agustus: [5, 0, 0, 0],
            },
          },
          {
            bab_atau_kegiatan: 'Bab 2: SPLDV',
            kode_tp: '8.2',
            alokasi_jp: 20,
            distribusi_bulan: {
              AGUSTUS: [0, 5, 5, 5],
              September: [5, 0, 0, 0],
            },
          },
        ],
      },
      promes_genap: {
        bulan: ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni'],
        baris: [
          {
            bab_atau_kegiatan: 'Bab 3: Teorema Pythagoras',
            kode_tp: '8.3',
            alokasi_jp: 25,
            distribusi_bulan: {
              Januari: [0, 5, 5, 5],
              februari: [5, 5, 0, 0],
            },
          },
        ],
      },
    },
    quota: { limit: 20, used: 5, remaining: 15 },
  };
}

test('getWeeksArray performs case-insensitive lookup and returns exact 4-element fallback', () => {
  assert.deepEqual(getWeeksArray({ juli: [0, 5, 5, 0] }, 'Juli'), [0, 5, 5, 0]);
  assert.deepEqual(getWeeksArray({ AGUSTUS: [3, 2] }, 'Agustus'), [3, 2, 0, 0]);
  assert.deepEqual(getWeeksArray(undefined, 'September'), [0, 0, 0, 0]);
  assert.deepEqual(getWeeksArray({ Oktober: 'invalid' as unknown }, 'Oktober'), [0, 0, 0, 0]);
});

test('stripLatexDollar removes LaTeX $ delimiters cleanly', () => {
  assert.equal(stripLatexDollar('Rumus $a^2 + b^2 = c^2$'), 'Rumus a^2 + b^2 = c^2');
});

test('computeAnnualTotals computes ATP, Prota Ganjil/Genap/Tahun, and Promes totals dynamically', () => {
  const sample = makeSampleAnnualPlan();
  const totals = computeAnnualTotals(sample.dokumen);
  assert.equal(totals.atpTotalJp, 60);
  assert.equal(totals.protaGanjilJp, 35);
  assert.equal(totals.protaGenapJp, 25);
  assert.equal(totals.protaTotalJp, 60);
  assert.equal(totals.promesGanjilTotalJp, 35);
  assert.equal(totals.promesGenapTotalJp, 25);
  // Juli week 3 = 5, week 4 = 5; Agustus week 1 = 5, week 2 = 5, week 3 = 5, week 4 = 5
  assert.equal(totals.promesGanjilWeekTotals[2], 5);
  assert.equal(totals.promesGanjilWeekTotals[3], 5);
  assert.equal(totals.promesGanjilWeekTotals[4], 5);
  assert.equal(totals.promesGanjilWeekTotals[5], 5);
});

test('annual filename builders format Excel and Word filenames accurately', () => {
  const sample = makeSampleAnnualPlan();
  assert.equal(
    buildAnnualExcelFilename(sample),
    'Administrasi_Tahunan_Matematika_Kelas_8_2026_2027.xlsx',
  );
  assert.equal(
    buildAnnualWordFilename(sample),
    'Paket_CP_TP_ATP_Prota_Promes_Matematika_Kelas_8.docx',
  );
});

test('buildAnnualWorkbook builds valid 4-sheet XLSX with cols, merges, and clean empty strings for zero weeks', () => {
  const sample = makeSampleAnnualPlan();
  const wb = buildAnnualWorkbook(sample);

  assert.deepEqual(wb.SheetNames, [
    'CP-TP-ATP',
    'Prota',
    'Promes Ganjil',
    'Promes Genap',
  ]);

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    assert.ok(Array.isArray(ws['!cols']) && ws['!cols'].length >= 7, `${name} should define !cols`);
    assert.ok(Array.isArray(ws['!merges']) && ws['!merges'].length >= 3, `${name} should define !merges`);
  }

  // Verify XLSX serializes to valid ZIP buffer (PK signature)
  const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' }) as Buffer;
  assert.ok(buf.byteLength > 4000, 'XLSX buffer should be substantial');
  assert.equal(buf[0], 0x50);
  assert.equal(buf[1], 0x4b);

  // Verify zero weeks in Promes Ganjil render as empty string "" and >0 render as number
  const promesGanjilAoa = XLSX.utils.sheet_to_json<Array<string | number>>(
    wb.Sheets['Promes Ganjil'],
    { header: 1, defval: '' },
  );
  const bab1Row = promesGanjilAoa.find((r) => r[1] === 'Bab 1: Pola Bilangan');
  assert.ok(bab1Row, 'Bab 1 row should exist in Promes Ganjil');
  assert.equal(bab1Row[4], ''); // Juli W1 = 0 -> ""
  assert.equal(bab1Row[5], ''); // Juli W2 = 0 -> ""
  assert.equal(bab1Row[6], 5); // Juli W3 = 5
  assert.equal(bab1Row[7], 5); // Juli W4 = 5
  assert.equal(bab1Row[8], 5); // Agustus W1 = 5
});

test('buildAnnualWordDocument packs a valid A4 Landscape DOCX ZIP buffer', async () => {
  const sample = makeSampleAnnualPlan();
  const doc = buildAnnualWordDocument(sample);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 5000, 'Annual Word Landscape DOCX should be substantial');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

function extractAnnualWordXml(zipBuffer: Buffer): string {
  let offset = 0;
  while (offset + 30 <= zipBuffer.length) {
    if (zipBuffer.readUInt32LE(offset) !== 0x04034b50) break;
    const compression = zipBuffer.readUInt16LE(offset + 8);
    let compSize = zipBuffer.readUInt32LE(offset + 18);
    const nameLen = zipBuffer.readUInt16LE(offset + 26);
    const extraLen = zipBuffer.readUInt16LE(offset + 28);
    const nameStart = offset + 30;
    const name = zipBuffer.toString('utf8', nameStart, nameStart + nameLen);
    const dataStart = nameStart + nameLen + extraLen;

    if (compSize === 0 && (zipBuffer.readUInt16LE(offset + 6) & 0x08) !== 0) {
      let scan = dataStart;
      while (scan + 4 <= zipBuffer.length) {
        if (zipBuffer.readUInt32LE(scan) === 0x08074b50) {
          compSize = scan - dataStart;
          break;
        }
        scan++;
      }
    }

    if (name === 'word/document.xml') {
      const slice = zipBuffer.subarray(dataStart, dataStart + compSize);
      return compression === 8
        ? inflateRawSync(slice).toString('utf8')
        : slice.toString('utf8');
    }

    let nextOffset = dataStart + compSize;
    if ((zipBuffer.readUInt16LE(offset + 6) & 0x08) !== 0) {
      nextOffset += zipBuffer.readUInt32LE(nextOffset) === 0x08074b50 ? 16 : 12;
    }
    offset = nextOffset;
  }
  throw new Error('word/document.xml not found in Annual DOCX buffer');
}

test('anonymous mode strips all school, teacher, principal, NIP, and signature blocks from Excel & Word Annual exports', async () => {
  const sample = makeSampleAnnualPlan();
  sample.identitas_terkunci.is_anonymous = true;

  const forbiddenList = [
    'SMP Negeri 1 Nusantara',
    'Siti Rahmawati',
    'Hendra Wijaya',
    'NIPPPK',
    '199205142022212008',
    '196904101995121003',
    'Satuan Pendidikan',
    'Penyusun',
    'Mengetahui,',
    'Kepala Sekolah,',
    'Guru Mata Pelajaran,',
  ];

  // 1. Check all 4 Excel sheets
  const wb = buildAnnualWorkbook(sample);
  for (const sheetName of wb.SheetNames) {
    const aoa = XLSX.utils.sheet_to_json<Array<string | number>>(wb.Sheets[sheetName], {
      header: 1,
      defval: '',
    });
    const flatText = aoa.flat().map(String).join('\n');
    for (const forbidden of forbiddenList) {
      assert.equal(
        flatText.includes(forbidden),
        false,
        `Anonymous Excel sheet "${sheetName}" must not include "${forbidden}"`,
      );
    }
    assert.equal(flatText.includes('Mata Pelajaran'), true, `${sheetName} should keep Mata Pelajaran`);
    assert.equal(flatText.includes('Tahun Ajaran'), true, `${sheetName} should keep Tahun Ajaran`);
    assert.equal(flatText.includes('Tahun Pelajaran'), false, `${sheetName} must not contain Tahun Pelajaran`);
    assert.equal(flatText.includes('TAHUN PELAJARAN'), false, `${sheetName} must not contain TAHUN PELAJARAN`);
  }

  // 2. Check Word Landscape DOCX XML
  const wordBuf = await Packer.toBuffer(buildAnnualWordDocument(sample));
  const wordXml = extractAnnualWordXml(wordBuf);
  for (const forbidden of forbiddenList) {
    assert.equal(
      wordXml.includes(forbidden),
      false,
      `Anonymous Annual Word DOCX must not include "${forbidden}"`,
    );
  }
  assert.equal(wordXml.includes('Mata Pelajaran'), true);
  assert.equal(wordXml.includes('Tahun Ajaran'), true);
  assert.equal(wordXml.includes('Tahun Pelajaran'), false);
  assert.equal(wordXml.includes('TAHUN PELAJARAN'), false);

  // 3. Control: non-anonymous teacher mode keeps identity & signature blocks
  const teacherSample = makeSampleAnnualPlan();
  const teacherWordBuf = await Packer.toBuffer(buildAnnualWordDocument(teacherSample));
  const teacherWordXml = extractAnnualWordXml(teacherWordBuf);
  assert.equal(teacherWordXml.includes('SMP Negeri 1 Nusantara'), true);
  assert.equal(teacherWordXml.includes('Siti Rahmawati, S.Pd.'), true);
  assert.equal(teacherWordXml.includes('Mengetahui,'), true);
});

test('AnnualExportBuilder Word enforces Times New Roman 11pt/14pt, Single 1.0 spacing, and dynamic theme colors', async () => {
  const sample = makeSampleAnnualPlan();
  const greenBuf = await Packer.toBuffer(
    buildAnnualWordDocument(sample, 'dark_green'),
  );
  const greenXml = extractAnnualWordXml(greenBuf);

  assert.equal(greenXml.includes('Times New Roman'), true);
  assert.equal(greenXml.includes('Calibri'), false);
  assert.equal(greenXml.includes('Arial'), false);

  const sizes = [...greenXml.matchAll(/w:sz w:val="(\d+)"/g)].map((m) => m[1]);
  assert.ok(sizes.length > 10, 'Expected explicit font size tags in Annual Word XML');
  for (const sz of sizes) {
    assert.ok(
      sz === '22' || sz === '28',
      `Unexpected font size w:sz=${sz} in Annual Word DOCX (only 22 and 28 allowed)`,
    );
  }
  assert.ok(sizes.includes('28'), 'Annual Word main titles should use 14pt (28)');
  assert.ok(sizes.includes('22'), 'Annual Word body & tables should use 11pt (22)');

  const spacings = [...greenXml.matchAll(/<w:spacing\b([^/>]*)\/>/g)].map((m) => m[1]);
  assert.ok(spacings.length > 10);
  for (const attrs of spacings) {
    assert.ok(
      attrs.includes('w:before="0"') &&
        attrs.includes('w:after="0"') &&
        attrs.includes('w:line="240"'),
      `Non-uniform spacing found in Annual Word DOCX: <w:spacing${attrs}/>`,
    );
  }

  assert.equal(greenXml.includes('14532D'), true);
  assert.equal(greenXml.includes('F0FDF4'), true);
  assert.equal(greenXml.includes('86EFAC'), true);
  assert.equal(greenXml.includes('1E3A8A'), false);
});

