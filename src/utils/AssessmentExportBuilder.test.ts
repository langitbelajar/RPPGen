import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import { Packer } from 'docx';
import * as XLSX from 'xlsx';
import type { FullAssessmentPackage, KisiKisiItem } from '../types';
import {
  buildAssessmentExcelFilename,
  buildExamPaperOnlyDocxFilename,
  buildFullAssessmentDocxFilename,
  calculateAssessmentProportion,
  chunkArray,
  computeAssessmentRekap,
  mergeAssessmentQuestions,
} from './helpers';
import {
  buildAssessmentWorkbook,
  buildExamPaperOnlyDocument,
  buildFullAssessmentDocument,
} from './AssessmentExportBuilder';

function extractDocxDocumentXml(zipBuffer: Buffer): string {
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
  throw new Error('word/document.xml not found in DOCX buffer');
}

function makeSamplePackage(isAnonymous: boolean): FullAssessmentPackage {
  const kisi: KisiKisiItem[] = [
    {
      nomor_soal: 1,
      tujuan_pembelajaran: 'Murid mengidentifikasi sisi miring segitiga siku-siku.',
      materi_pokok: 'Teorema Pythagoras',
      jenis_stimulus: 'Ilustrasi konstruksi tangga',
      indikator_soal: 'Disajikan narasi tangga bersandar, murid menentukan sisi miring.',
      level_kognitif: 'LOTS',
      taksonomi_bloom: 'C2',
      bentuk_soal: 'Pilihan Ganda',
      bobot_skor: 2,
    },
    {
      nomor_soal: 2,
      tujuan_pembelajaran: 'Murid menerapkan rumus Pythagoras pada kasus nyata.',
      materi_pokok: 'Aplikasi Pythagoras',
      jenis_stimulus: 'Tabel data ukuran taman',
      indikator_soal: 'Disajikan tabel panjang dan lebar taman, murid menghitung diagonal.',
      level_kognitif: 'MOTS',
      taksonomi_bloom: 'C3',
      bentuk_soal: 'Pilihan Ganda',
      bobot_skor: 2,
    },
    {
      nomor_soal: 3,
      tujuan_pembelajaran: 'Murid mengevaluasi klaim lintasan terpendek.',
      materi_pokok: 'Penalaran Pythagoras',
      jenis_stimulus: 'Studi kasus peta rute bersepeda',
      indikator_soal: 'Disajikan dua rute bersepeda, murid mengevaluasi rute tercepat dan alasannya.',
      level_kognitif: 'HOTS',
      taksonomi_bloom: 'C5',
      bentuk_soal: 'Uraian',
      bobot_skor: 6,
    },
  ];

  const items = mergeAssessmentQuestions(kisi, [
    {
      nomor_soal: 3,
      bentuk_soal: 'Uraian',
      stimulus: 'Rute A menempuh 6 km ke utara lalu 8 km ke timur. Rute B langsung lurus sepanjang 11 km.',
      pertanyaan: 'Evaluasilah rute manakah yang lebih pendek dan buktikan dengan perhitungan!',
      kunci_jawaban: 'Rute A berjarak 14 km; jarak lurus sebenarnya 10 km sehingga rute lurus 11 km tetap lebih pendek 3 km dari Rute A.',
      pedoman_penskoran: 'Skor 2 menghitung total Rute A; skor 2 menghitung jarak Pythagoras; skor 2 menyimpulkan dengan tepat.',
      bobot_skor: 6,
    },
    {
      nomor_soal: 1,
      bentuk_soal: 'Pilihan Ganda',
      stimulus: 'Sebuah tangga disandarkan pada dinding tegak lurus lantai.',
      pertanyaan: 'Bagian yang berperan sebagai sisi miring segitiga siku-siku adalah...',
      opsi: {
        A: 'Panjang tangga',
        B: 'Tinggi dinding',
        C: 'Jarak kaki tangga ke dinding',
        D: 'Sudut antara lantai dan dinding',
      },
      kunci_jawaban: 'A',
      pembahasan: 'Tangga berada tepat di depan sudut siku-siku antara dinding dan lantai.',
      bobot_skor: 2,
    },
    {
      nomor_soal: 2,
      bentuk_soal: 'Pilihan Ganda',
      stimulus: 'Taman berbentuk persegi panjang memiliki panjang 8 m dan lebar 6 m.',
      pertanyaan: 'Panjang jalur diagonal taman tersebut adalah...',
      opsi: { A: '10 m', B: '12 m', C: '14 m', D: '16 m' },
      kunci_jawaban: 'A',
      pembahasan: 'Diagonal = akar(8^2 + 6^2) = akar(100) = 10 m.',
      bobot_skor: 2,
    },
  ]);

  return {
    identitas_terkunci: {
      full_name: 'Dewi Kartika, S.Pd.',
      nip_type: 'NIPPPK',
      nip: '199105122022212004',
      subject_area: 'Matematika',
      school_name: 'SMP Negeri 2 Harapan',
      principal_name: 'Drs. Ahmad Fauzi',
      principal_nip_type: 'NIP',
      principal_nip: '197103081998021002',
      ...(isAnonymous ? { is_anonymous: true } : {}),
    },
    app_settings: { active_semester: 'Genap', academic_year: '2026/2027' },
    metadata_asesmen: {
      kelas: 'Kelas 8',
      grade_level: 8,
      fase: 'D',
      subject_area: 'Matematika',
      semester: 'Genap',
      tahun_ajaran: '2026/2027',
      chapter_title: 'Bab 4: Teorema Pythagoras',
      cp_text:
        'Geometri: Murid dapat menunjukkan kebenaran Teorema Pythagoras dan menerapkannya pada segitiga siku-siku.',
      assessment_type: 'Asesmen Sumatif Lingkup Materi (Akhir Bab)',
      duration_minutes: 80,
      alokasi_waktu: '80 menit',
      tanggal_dibuat: '26 Desember 2026',
    },
    rekap_proporsi: computeAssessmentRekap(kisi, items),
    kisi_kisi: kisi,
    items,
    audit_warnings: [],
  };
}

test('calculateAssessmentProportion computes exact 30/40/30 splits for presets and edge cases', () => {
  const std = calculateAssessmentProportion(15, 5);
  assert.equal(std.total, 20);
  assert.equal(std.lotsCount, 6);
  assert.equal(std.motsCount, 8);
  assert.equal(std.hotsCount, 6);
  assert.equal(std.lotsPct, 30);
  assert.equal(std.motsPct, 40);
  assert.equal(std.hotsPct, 30);

  const ringkas = calculateAssessmentProportion(7, 3);
  assert.equal(ringkas.total, 10);
  assert.equal(ringkas.lotsCount, 3);
  assert.equal(ringkas.motsCount, 4);
  assert.equal(ringkas.hotsCount, 3);

  const lengkap = calculateAssessmentProportion(20, 5);
  assert.equal(lengkap.total, 25);
  assert.equal(lengkap.lotsCount + lengkap.motsCount + lengkap.hotsCount, 25);

  const single = calculateAssessmentProportion(1, 0);
  assert.equal(single.total, 1);
  assert.equal(single.lotsCount + single.motsCount + single.hotsCount, 1);
});

test('chunkArray splits blueprint into batches of max 10 items and mergeAssessmentQuestions sorts cleanly', () => {
  const arr = Array.from({ length: 25 }, (_, i) => i + 1);
  const chunks = chunkArray(arr, 10);
  assert.equal(chunks.length, 3);
  assert.equal(chunks[0].length, 10);
  assert.equal(chunks[1].length, 10);
  assert.equal(chunks[2].length, 5);

  const pkg = makeSamplePackage(false);
  assert.deepEqual(
    pkg.items.map((it) => it.nomor_soal),
    [1, 2, 3],
  );
  assert.equal(pkg.items[0].level_kognitif, 'LOTS');
  assert.equal(pkg.items[1].level_kognitif, 'MOTS');
  assert.equal(pkg.items[2].level_kognitif, 'HOTS');
  assert.equal(pkg.rekap_proporsi.skor_maksimal, 10);
});

test('assessment filename builders format Word and Excel filenames accurately', () => {
  const pkg = makeSamplePackage(false);
  assert.equal(
    buildFullAssessmentDocxFilename(pkg),
    'Paket_Asesmen_Matematika_Bab_4_Teorema_Pythagoras_Kelas_8.docx',
  );
  assert.equal(
    buildExamPaperOnlyDocxFilename(pkg),
    'Naskah_Soal_Matematika_Bab_4_Teorema_Pythagoras_Kelas_8.docx',
  );
  assert.equal(
    buildAssessmentExcelFilename(pkg),
    'Kisi_Kisi_Asesmen_Matematika_Bab_4_Teorema_Pythagoras_Kelas_8.xlsx',
  );
});

test('Word Full Assessment & Exam-Only DOCX preserve teacher identity and strip answers from exam paper', async () => {
  const teacherPkg = makeSamplePackage(false);

  const fullBuf = await Packer.toBuffer(buildFullAssessmentDocument(teacherPkg));
  const fullXml = extractDocxDocumentXml(fullBuf);
  assert.equal(fullXml.includes('KISI-KISI ASESMEN BERBASIS ANALISIS'), true);
  assert.equal(fullXml.includes('KUNCI JAWABAN, PEMBAHASAN'), true);
  assert.equal(fullXml.includes('SMP Negeri 2 Harapan'), true);
  assert.equal(fullXml.includes('Dewi Kartika, S.Pd.'), true);
  assert.equal(fullXml.includes('Drs. Ahmad Fauzi'), true);
  assert.equal(fullXml.includes('Mengetahui,'), true);
  assert.equal(fullXml.includes('Nilai Akhir = (Skor Perolehan / Skor Maksimal)'), true);
  assert.equal(fullXml.includes('Tahun Ajaran'), true);
  assert.equal(fullXml.includes('TAHUN AJARAN'), true);
  assert.equal(fullXml.includes('Tahun Pelajaran'), false);
  assert.equal(fullXml.includes('TAHUN PELAJARAN'), false);
  assert.equal(fullXml.includes('Capaian Pembelajaran (CP):'), true);
  assert.equal(fullXml.includes('Teorema Pythagoras'), true);

  const paperBuf = await Packer.toBuffer(buildExamPaperOnlyDocument(teacherPkg));
  const paperXml = extractDocxDocumentXml(paperBuf);
  assert.equal(paperXml.includes('SMP NEGERI 2 HARAPAN'), true);
  assert.equal(paperXml.includes('TAHUN AJARAN'), true);
  assert.equal(paperXml.includes('TAHUN PELAJARAN'), false);
  assert.equal(paperXml.includes('Nama Murid:'), true);
  assert.equal(paperXml.includes('PILIHAN GANDA'), true);
  assert.equal(paperXml.includes('URAIAN'), true);
  for (const leak of [
    'KUNCI JAWABAN',
    'Pembahasan Analitis',
    'Pedoman Pembagian Skor',
    'Mengetahui,',
    'Kepala Sekolah,',
    'LOTS',
    'MOTS',
    'HOTS',
  ]) {
    assert.equal(
      paperXml.includes(leak),
      false,
      `Exam-only paper must not leak "${leak}"`,
    );
  }
});

test('Anonymous mode strips all school, teacher, principal, NIP, and signature blocks from Word and Excel assessment exports', async () => {
  const anonPkg = makeSamplePackage(true);

  const fullBuf = await Packer.toBuffer(buildFullAssessmentDocument(anonPkg));
  const fullXml = extractDocxDocumentXml(fullBuf);
  const paperBuf = await Packer.toBuffer(buildExamPaperOnlyDocument(anonPkg));
  const paperXml = extractDocxDocumentXml(paperBuf);

  const wb = buildAssessmentWorkbook(anonPkg);
  assert.deepEqual(wb.SheetNames, ['Kisi-Kisi Asesmen', 'Kunci & Penskoran']);
  const excelCsv = wb.SheetNames.map((name) =>
    XLSX.utils.sheet_to_csv(wb.Sheets[name]),
  ).join('\n');

  for (const forbidden of [
    'SMP Negeri 2 Harapan',
    'Dewi Kartika',
    'Ahmad Fauzi',
    'NIPPPK',
    '199105122022212004',
    '197103081998021002',
    'Mengetahui,',
    'Kepala Sekolah,',
    'Nama Sekolah',
    'Penyusun',
  ]) {
    assert.equal(
      fullXml.includes(forbidden),
      false,
      `Anonymous full assessment DOCX must not include "${forbidden}"`,
    );
    assert.equal(
      paperXml.includes(forbidden),
      false,
      `Anonymous exam paper DOCX must not include "${forbidden}"`,
    );
    assert.equal(
      excelCsv.includes(forbidden),
      false,
      `Anonymous assessment Excel must not include "${forbidden}"`,
    );
  }

  // Control: Teacher mode Excel preserves school, teacher, principal, NIP, Tahun Ajaran, and CP
  const teacherWb = buildAssessmentWorkbook(makeSamplePackage(false));
  const teacherCsv = XLSX.utils.sheet_to_csv(teacherWb.Sheets['Kisi-Kisi Asesmen']);
  assert.equal(teacherCsv.includes('SMP Negeri 2 Harapan'), true);
  assert.equal(teacherCsv.includes('Dewi Kartika, S.Pd.'), true);
  assert.equal(teacherCsv.includes('Drs. Ahmad Fauzi'), true);
  assert.equal(teacherCsv.includes('Tahun Ajaran'), true);
  assert.equal(teacherCsv.includes('Tahun Pelajaran'), false);
  assert.equal(teacherCsv.includes('Capaian Pembelajaran'), true);
  assert.equal(teacherCsv.includes('Teorema Pythagoras'), true);
});

test('AssessmentExportBuilder Word enforces Times New Roman 11pt/14pt, Single 1.0 spacing, and dynamic theme colors', async () => {
  const pkg = makeSamplePackage(false);

  const blackFullBuf = await Packer.toBuffer(
    buildFullAssessmentDocument(pkg, 'black'),
  );
  const blackFullXml = extractDocxDocumentXml(blackFullBuf);

  assert.equal(blackFullXml.includes('Times New Roman'), true);
  assert.equal(blackFullXml.includes('Calibri'), false);
  assert.equal(blackFullXml.includes('Arial'), false);

  const sizes = [...blackFullXml.matchAll(/w:sz w:val="(\d+)"/g)].map((m) => m[1]);
  assert.ok(sizes.length > 10);
  for (const sz of sizes) {
    assert.ok(
      sz === '22' || sz === '28',
      `Unexpected font size w:sz=${sz} in Assessment DOCX (only 22 and 28 allowed)`,
    );
  }
  assert.ok(sizes.includes('28'), 'Assessment main titles should use 14pt (28)');
  assert.ok(sizes.includes('22'), 'Assessment body/tables/options should use 11pt (22)');

  const spacings = [...blackFullXml.matchAll(/<w:spacing\b([^/>]*)\/>/g)].map(
    (m) => m[1],
  );
  assert.ok(spacings.length > 10);
  for (const attrs of spacings) {
    assert.ok(
      attrs.includes('w:before="0"') &&
        attrs.includes('w:after="0"') &&
        attrs.includes('w:line="240"'),
      `Non-uniform spacing found in Assessment DOCX: <w:spacing${attrs}/>`,
    );
  }

  assert.equal(blackFullXml.includes('111827'), true);
  assert.equal(blackFullXml.includes('F3F4F6'), true);
  assert.equal(blackFullXml.includes('374151'), true);
  assert.equal(blackFullXml.includes('1E3A8A'), false);

  // Dark orange exam-only paper
  const orangePaperBuf = await Packer.toBuffer(
    buildExamPaperOnlyDocument(pkg, 'dark_orange'),
  );
  const orangePaperXml = extractDocxDocumentXml(orangePaperBuf);
  assert.equal(orangePaperXml.includes('C2410C'), true);
  assert.equal(orangePaperXml.includes('FFF7ED'), true);
  assert.equal(orangePaperXml.includes('FDBA74'), true);
  assert.equal(orangePaperXml.includes('1E3A8A'), false);
});

