import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildSelectedCpText,
  extractRelevantCpForChapter,
  parseCpIntoElements,
  selectBestProcessClause,
  splitClausesOutsideParens,
} from './cpClauseFilter';

const SAMPLE_IPA_CP = [
  'Pada akhir Fase D, murid memiliki kemampuan sebagai berikut:',
  '1. Pemahaman IPA: Menelaah hasil identifikasi makhluk hidup dan organisasi kehidupan; menganalisis klasifikasi, sifat, dan perubahan materi; melakukan pengukuran terhadap aspek fisis yang mereka temui; menganalisis gelombang dan pemanfaatannya dalam kehidupan sehari-hari; menganalisis gejala kemagnetan dan kelistrikan; menganalisis sistem tata surya dan gerak bumi-bulan-matahari; membuat keputusan untuk menghindari zat aditif dan adiktif; serta memahami pewarisan sifat dan bioteknologi.',
  '2. Keterampilan Proses: Mampu menerapkan keterampilan proses yang meliputi: Mengamati (melakukan pengamatan terhadap fenomena dan peristiwa secara sistematis); Mempertanyakan dan Memprediksi (mengidentifikasi pertanyaan ilmiah yang dapat diselidiki dan membuat prediksi); Merencanakan dan Melakukan Penyelidikan (merencanakan dan melakukan langkah operasional untuk menjawab pertanyaan); Memproses, Menganalisis Data dan Informasi (mengolah data dalam bentuk tabel, grafik, dan model serta menjelaskan hasil pengamatan dan pola atau hubungan pada data; murid mengumpulkan data dari penyelidikan yang dilakukannya, serta menggunakan pemahaman sains untuk mengidentifikasi hubungan dan menarik kesimpulan berdasarkan bukti); Mengevaluasi dan Refleksi (mengevaluasi kesimpulan melalui perbandingan dengan teori yang ada); serta Mengomunikasikan Hasil (mengomunikasikan hasil penyelidikan secara utuh).',
].join('\n');

const SAMPLE_IPS_CP = [
  'Pada akhir Fase D, murid memiliki kemampuan sebagai berikut:',
  '1. Pemahaman Konsep: Memahami keberagaman kondisi geografis Indonesia; memahami interaksi sosial dan lembaga sosial; menganalisis kegiatan ekonomi masyarakat.',
  '2. Keterampilan Proses: Menerapkan pemahaman konsep melalui pendekatan keterampilan proses dengan cara mengamati fenomena dan peristiwa secara sistematis; menanya untuk merumuskan masalah dan memprediksinya; mengumpulkan informasi dari berbagai sumber; mengolah informasi dan menganalisis keterkaitan data; menguji dan menerapkan konsep dalam kehidupan nyata; mengevaluasi dan merefleksi proses pembelajaran; serta mengomunikasikan hasil secara lisan dan tulisan.',
].join('\n');

const SAMPLE_MATH_CP = [
  'Pada akhir Fase D, murid memiliki kemampuan sebagai berikut:',
  '1. Bilangan: Murid dapat membandingkan bilangan bulat dan rasional termasuk 3.5. Murid dapat menerapkan faktorisasi prima.',
  '2. Aljabar: Murid dapat mengenali pola bilangan. Murid dapat memahami relasi dan fungsi (domain, kodomain, range) serta menyajikannya dalam bentuk diagram, tabel, himpunan pasangan berurutan, dan grafik; menentukan persamaan garis lurus; serta menyelesaikan sistem persamaan linear dua variabel.',
  '3. Geometri: Murid dapat menunjukkan kebenaran Teorema Pythagoras dan menerapkannya pada segitiga siku-siku. Murid dapat menjelaskan kesebangunan bangun datar.',
  '4. Analisis Data dan Peluang: Murid dapat menyajikan data dalam diagram dan menentukan ukuran pemusatan dan penyebaran data statistika serta peluang empiris.',
].join('\n');

const SAMPLE_SENI_CP =
  '[Seni Rupa] Murid mampu menggambar perspektif; menerapkan proporsi dan ruang. [Seni Musik] Murid mampu memainkan pola ritme; dan merangkai melodi sederhana.';

const SAMPLE_BAHASA_CP = [
  '1. Menyimak: Murid mampu menganalisis gagasan utama dari berbagai paparan lisan.',
  '2. Membaca dan Memirsa: Murid mampu mengevaluasi informasi visual dan bacaan.',
  '3. Menulis: Murid mampu menyampaikan gagasan secara logis dalam tulisan.',
].join('\n');

test('splitClausesOutsideParens preserves semicolons inside parentheses and splits outside parens cleanly', () => {
  const raw =
    'Mengamati (melakukan pengamatan; mencatat data); Memproses, Menganalisis Data dan Informasi (mengolah data dalam bentuk tabel, grafik; murid mengumpulkan data dari penyelidikan); serta Mengomunikasikan Hasil.';
  const parts = splitClausesOutsideParens(raw);
  assert.equal(parts.length, 3);
  assert.equal(parts[0], 'Mengamati (melakukan pengamatan; mencatat data).');
  assert.equal(
    parts[1],
    'Memproses, Menganalisis Data dan Informasi (mengolah data dalam bentuk tabel, grafik; murid mengumpulkan data dari penyelidikan).',
  );
  assert.equal(parts[2], 'Mengomunikasikan Hasil.');
});

test('parseCpIntoElements strips opening leads and IPA/IPS process leads while keeping parenthetical clauses intact', () => {
  const ipaGroups = parseCpIntoElements(SAMPLE_IPA_CP);
  assert.equal(ipaGroups.length, 2);
  assert.equal(ipaGroups[0].elementName, 'Pemahaman IPA');
  assert.equal(ipaGroups[0].isProcessElement, false);
  assert.equal(ipaGroups[0].clauses.length, 8);
  assert.equal(
    ipaGroups[0].clauses[7].text,
    'Memahami pewarisan sifat dan bioteknologi.',
  );

  assert.equal(ipaGroups[1].elementName, 'Keterampilan Proses');
  assert.equal(ipaGroups[1].isProcessElement, true);
  assert.equal(ipaGroups[1].clauses.length, 6);
  assert.ok(
    ipaGroups[1].clauses[3].text.startsWith('Memproses, Menganalisis Data dan Informasi ('),
  );
  assert.ok(
    ipaGroups[1].clauses[3].text.includes('; murid mengumpulkan data'),
  );

  const ipsGroups = parseCpIntoElements(SAMPLE_IPS_CP);
  assert.equal(ipsGroups.length, 2);
  assert.equal(ipsGroups[1].isProcessElement, true);
  assert.equal(ipsGroups[1].clauses.length, 7);
  assert.ok(ipsGroups[1].clauses[0].text.startsWith('Mengamati fenomena'));

  const mathGroups = parseCpIntoElements(SAMPLE_MATH_CP);
  assert.equal(mathGroups.length, 4);
  assert.equal(mathGroups[0].clauses.length, 2);
  assert.ok(mathGroups[0].clauses[0].text.includes('3.5'));
  assert.equal(mathGroups[1].clauses.length, 4);

  const seniGroups = parseCpIntoElements(SAMPLE_SENI_CP);
  assert.equal(seniGroups.length, 2);
  assert.equal(seniGroups[0].elementName, 'Seni Rupa');
  assert.equal(seniGroups[1].elementName, 'Seni Musik');
  assert.equal(seniGroups[1].clauses[1].text, 'Merangkai melodi sederhana.');
});

test('extractRelevantCpForChapter filters IPA Bab 4 and auto-pairs exactly 1 matching Keterampilan Proses', () => {
  const result = extractRelevantCpForChapter(
    SAMPLE_IPA_CP,
    'Bab 4: Getaran, Gelombang, dan Cahaya',
  );
  assert.equal(result.hasDirectMatch, true);
  assert.equal(result.matchedContentIds.length, 1);
  assert.ok(result.autoProcessId);
  assert.equal(result.matchedIds.length, 2);
  assert.equal(
    result.formattedFocusedCp,
    [
      'Pemahaman IPA: Menganalisis gelombang dan pemanfaatannya dalam kehidupan sehari-hari.',
      'Keterampilan Proses: Memproses, Menganalisis Data dan Informasi (mengolah data dalam bentuk tabel, grafik, dan model serta menjelaskan hasil pengamatan dan pola atau hubungan pada data; murid mengumpulkan data dari penyelidikan yang dilakukannya, serta menggunakan pemahaman sains untuk mengidentifikasi hubungan dan menarik kesimpulan berdasarkan bukti).',
    ].join('\n'),
  );
});

test('selectBestProcessClause pairs each verb/topic category to the exact supporting process skill for IPA and IPS', () => {
  const ipaProc = parseCpIntoElements(SAMPLE_IPA_CP)[1].clauses;
  const ipsProc = parseCpIntoElements(SAMPLE_IPS_CP)[1].clauses;

  // Mengevaluasi / menghindari / keputusan -> Mengevaluasi dan Refleksi
  const evalClause = selectBestProcessClause(
    ipaProc,
    'Membuat keputusan untuk menghindari zat aditif dan adiktif.',
    'Bab 5: Zat Aditif dan Adiktif',
  );
  assert.ok(evalClause?.text.startsWith('Mengevaluasi dan Refleksi'));

  // Pengukuran / bioteknologi -> Merencanakan dan Melakukan Penyelidikan
  const ukurClause = selectBestProcessClause(
    ipaProc,
    'Melakukan pengukuran terhadap aspek fisis yang mereka temui.',
    'Bab 1: Hakikat Sains dan Pengukuran',
  );
  assert.ok(ukurClause?.text.startsWith('Merencanakan dan Melakukan Penyelidikan'));

  const bioClause = selectBestProcessClause(
    ipaProc,
    'Memahami pewarisan sifat dan bioteknologi.',
    'Bab 6: Bioteknologi',
  );
  assert.ok(bioClause?.text.startsWith('Merencanakan dan Melakukan Penyelidikan'));

  // Identifikasi makhluk hidup -> Mengamati
  const amatiClause = selectBestProcessClause(
    ipaProc,
    'Menelaah hasil identifikasi makhluk hidup dan organisasi kehidupan.',
    'Bab 2: Klasifikasi Makhluk Hidup',
  );
  assert.ok(amatiClause?.text.startsWith('Mengamati'));

  // IPS keberagaman kondisi geografis -> Mengamati
  const ipsGeo = selectBestProcessClause(
    ipsProc,
    'Memahami keberagaman kondisi geografis Indonesia.',
    'Tema 1: Keberagaman Kondisi Geografis',
  );
  assert.ok(ipsGeo?.text.startsWith('Mengamati'));

  // IPS menganalisis ekonomi -> mengolah informasi
  const ipsEcon = selectBestProcessClause(
    ipsProc,
    'Menganalisis kegiatan ekonomi masyarakat.',
    'Tema 3: Kegiatan Ekonomi',
  );
  assert.ok(ipsEcon?.text.toLowerCase().includes('mengolah informasi'));

  // Memprediksi / hipotesis -> Mempertanyakan dan Memprediksi
  const predClause = selectBestProcessClause(
    ipaProc,
    'Membuat hipotesis dan memprediksi hasil percobaan.',
    'Bab 1: Metode Ilmiah',
  );
  assert.ok(predClause?.text.startsWith('Mempertanyakan dan Memprediksi'));

  // Mengomunikasikan / menyajikan -> Mengomunikasikan Hasil
  const commClause = selectBestProcessClause(
    ipaProc,
    'Menyajikan dan mengomunikasikan laporan hasil.',
    'Bab 8: Presentasi Sains',
  );
  assert.ok(commClause?.text.startsWith('Mengomunikasikan Hasil'));
});

test('extractRelevantCpForChapter matches Matematika Relasi & Fungsi and SMP synonym groups cleanly', () => {
  // Matematika: Relasi dan Fungsi -> MUST exclude persamaan garis lurus & statistika
  const relasiRes = extractRelevantCpForChapter(
    SAMPLE_MATH_CP,
    'Bab 4: Relasi dan Fungsi',
  );
  assert.equal(relasiRes.hasDirectMatch, true);
  assert.equal(relasiRes.matchedContentIds.length, 1);
  assert.equal(relasiRes.autoProcessId, null);
  assert.ok(relasiRes.formattedFocusedCp.includes('relasi dan fungsi (domain, kodomain, range)'));
  assert.equal(relasiRes.formattedFocusedCp.includes('persamaan garis lurus'), false);
  assert.equal(relasiRes.formattedFocusedCp.includes('statistika'), false);

  // Matematika: Persamaan Garis Lurus
  const garisRes = extractRelevantCpForChapter(
    SAMPLE_MATH_CP,
    'Bab 5: Persamaan Garis Lurus',
  );
  assert.equal(garisRes.hasDirectMatch, true);
  assert.ok(garisRes.formattedFocusedCp.includes('persamaan garis lurus'));
  assert.equal(garisRes.formattedFocusedCp.includes('relasi dan fungsi'), false);

  // Matematika: Teorema Pythagoras
  const pythRes = extractRelevantCpForChapter(
    SAMPLE_MATH_CP,
    'Bab 4: Teorema Pythagoras',
  );
  assert.equal(pythRes.hasDirectMatch, true);
  assert.equal(pythRes.matchedIds.length, 1);
  assert.ok(pythRes.formattedFocusedCp.includes('Teorema Pythagoras'));

  // IPA: Hakikat Sains -> Pengukuran terhadap aspek fisis + Merencanakan & Melakukan Penyelidikan
  const sainsRes = extractRelevantCpForChapter(
    SAMPLE_IPA_CP,
    'Bab 1: Hakikat Ilmu Sains dan Metode Ilmiah',
  );
  assert.equal(sainsRes.hasDirectMatch, true);
  assert.ok(sainsRes.formattedFocusedCp.includes('pengukuran terhadap aspek fisis'));
  assert.ok(sainsRes.formattedFocusedCp.includes('Merencanakan dan Melakukan Penyelidikan'));

  // IPA: Unsur, Senyawa, dan Campuran -> klasifikasi, sifat, dan perubahan materi
  const zatRes = extractRelevantCpForChapter(
    SAMPLE_IPA_CP,
    'Bab 5: Unsur, Senyawa, dan Campuran',
  );
  assert.equal(zatRes.hasDirectMatch, true);
  assert.ok(zatRes.formattedFocusedCp.includes('perubahan materi'));
  assert.ok(zatRes.formattedFocusedCp.includes('Memproses, Menganalisis Data dan Informasi'));

  // Fallback when no clause directly matches (Bahasa Indonesia)
  const noMatch = extractRelevantCpForChapter(SAMPLE_BAHASA_CP, 'Bab 3: Menjelajah Nusantara');
  assert.equal(noMatch.hasDirectMatch, false);
  assert.deepEqual(noMatch.matchedIds, []);
  assert.equal(noMatch.autoProcessId, null);
  assert.equal(noMatch.formattedFocusedCp, SAMPLE_BAHASA_CP);

  // Manual swap via buildSelectedCpText
  const ipaGroups = parseCpIntoElements(SAMPLE_IPA_CP);
  const custom = buildSelectedCpText(ipaGroups, [
    zatRes.matchedContentIds[0],
    ipaGroups[1].clauses[0].id,
  ]);
  assert.ok(custom.includes('Pemahaman IPA:'));
  assert.ok(custom.includes('Keterampilan Proses: Mengamati'));

  // IPA: Zat Aditif dan Adiktif -> menghindari zat aditif dan adiktif + Mengevaluasi dan Refleksi
  const aditifRes = extractRelevantCpForChapter(
    SAMPLE_IPA_CP,
    'Bab 5: Zat Aditif dan Zat Adiktif',
  );
  assert.equal(aditifRes.hasDirectMatch, true);
  assert.ok(aditifRes.formattedFocusedCp.includes('zat aditif dan adiktif'));
  assert.ok(aditifRes.formattedFocusedCp.includes('Mengevaluasi dan Refleksi'));

  // IPA: Tekanan pada Zat dan Penerapannya (with tekanan clause)
  const ipaWithTekanan = [
    '1. Pemahaman IPA: Memahami gerak, gaya, usaha, energi, dan tekanan pada zat; menganalisis gelombang dan pemanfaatannya; serta membuat keputusan untuk menghindari zat aditif dan adiktif.',
    '2. Keterampilan Proses: Mampu menerapkan keterampilan proses yang meliputi: Mengamati (melakukan pengamatan); Memproses, Menganalisis Data dan Informasi (mengolah data); serta Mengevaluasi dan Refleksi (mengevaluasi kesimpulan).',
  ].join('\n');
  const tekananRes = extractRelevantCpForChapter(
    ipaWithTekanan,
    'Bab 4. Tekanan pada Zat dan Penerapannya',
  );
  assert.equal(tekananRes.hasDirectMatch, true);
  assert.ok(tekananRes.formattedFocusedCp.includes('tekanan pada zat'));
  assert.equal(tekananRes.formattedFocusedCp.includes('zat aditif'), false);
  assert.ok(tekananRes.formattedFocusedCp.includes('Keterampilan Proses:'));
});
