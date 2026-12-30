import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_SCHOOL_PROFILE,
  applyJpPattern,
  buildAllMeetingsFilename,
  buildFullChapterRppmFilename,
  buildLkmOnlyFilename,
  buildSingleMeetingFilename,
  calculateTotalMinutes,
  cleanItem,
  computeRecommendedMeetings,
  distributeJpToMeetings,
  extractAnnualGradeRef,
  extractMeetingJp,
  filterCurriculumByEdition,
  findChapterRef,
  flattenChaptersForGrade,
  formatCpDisplayText,
  formatIndonesianDateFromIso,
  formatNipDisplay,
  formatSignaturePlaceAndDate,
  getCurriculumEditionLabel,
  getCurriculumEditionShortLabel,
  getDefaultJpForSubject,
  getSavedJpPerWeek,
  getUniqueCurriculumSubjects,
  isExamOnlyProtaRow,
  mergeSchoolProfilePreservingMeta,
  needsTeacherOnboarding,
  normalizeCurriculumEdition,
  normalizeCurriculumList,
  normalizeIdentitas,
  normalizeMiskonsepsiItem,
  normalizePrintCity,
  normalizePrintDateIso,
  normalizeSchoolProfile,
  parseChapterLines,
  parseElementBadges,
  parseSafeChapters,
  predictChapterTargetJP,
  rebalanceReadiness,
  resizeJpPerMeeting,
  sumJpPerMeeting,
  toDisplayList,
  toDisplayText,
  toStringList,
} from './helpers';
import type {
  CurriculumMasterItem,
  GenerateAnnualPlanResponse,
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
  SchoolProfile,
} from '../types';

test('formatNipDisplay handles NIP and NIPPPK cleanly', () => {
  assert.equal(formatNipDisplay('NIP', '198501012010011001'), 'NIP. 198501012010011001');
  assert.equal(formatNipDisplay('NIPPPK', '199203042022212005'), 'NIPPPK. 199203042022212005');
  assert.equal(formatNipDisplay('NIPPPK', ''), 'NIPPPK. -');
});

test('parseSafeChapters and normalizeCurriculumList handle array, JSON string, and malformed string safely', () => {
  assert.deepEqual(parseSafeChapters(['Bab 1', 'Bab 2']), ['Bab 1', 'Bab 2']);
  assert.deepEqual(parseSafeChapters('["Bab 1: Aljabar","Bab 2: SPLDV"]'), [
    'Bab 1: Aljabar',
    'Bab 2: SPLDV',
  ]);
  assert.deepEqual(parseSafeChapters('Bab 1\nBab 2'), ['Bab 1', 'Bab 2']);
  assert.deepEqual(parseSafeChapters(null), []);

  const list = normalizeCurriculumList([
    {
      id: 'cp-json',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Ganjil',
      elemen: 'Aljabar',
      cp_text: 'Murid memahami SPLDV.',
      chapters: '["Bab 1: Pola Bilangan", "Bab 2: SPLDV"]',
    },
  ]);
  assert.equal(list.length, 1);
  assert.deepEqual(list[0].chapters, ['Bab 1: Pola Bilangan', 'Bab 2: SPLDV']);
});

test('flattenChaptersForGrade filters by grade and active semester while binding parent CP', () => {
  const curriculum: CurriculumMasterItem[] = [
    {
      id: 'cp-1',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Ganjil',
      elemen: 'Aljabar',
      cp_text: 'Murid dapat menyelesaikan SPLDV dalam kehidupan sehari-hari.',
      chapters: ['Bab 1: Pola Bilangan', 'Bab 2: SPLDV'],
    },
    {
      id: 'cp-2',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Genap',
      elemen: 'Geometri',
      cp_text: 'Murid dapat membuktikan Teorema Pythagoras.',
      chapters: ['Bab 3: Teorema Pythagoras'],
    },
    {
      id: 'cp-3',
      subject_area: 'Matematika',
      grade_level: 7,
      semester: 'Ganjil',
      elemen: 'Bilangan',
      cp_text: 'Murid dapat mengoperasikan bilangan bulat.',
      chapters: ['Bab 1: Bilangan Bulat'],
    },
  ];

  const ganjil8 = flattenChaptersForGrade(curriculum, 8, 'Ganjil');
  assert.equal(ganjil8.length, 2);
  assert.equal(ganjil8[0].chapterTitle, 'Bab 1: Pola Bilangan');
  assert.equal(ganjil8[1].cpText, 'Murid dapat menyelesaikan SPLDV dalam kehidupan sehari-hari.');

  const genap8 = flattenChaptersForGrade(curriculum, 8, 'Genap');
  assert.equal(genap8.length, 1);
  assert.equal(genap8[0].chapterTitle, 'Bab 3: Teorema Pythagoras');
});

test('parseChapterLines splits multi-line pasted chapters and removes numbering/duplicates', () => {
  const parsed = parseChapterLines(
    '1. Bilangan Bulat\n2) Aljabar Dasar\n- Bilangan Bulat\n  • Persamaan Linear ',
    ['Statistika'],
  );
  assert.deepEqual(parsed, [
    'Statistika',
    'Bilangan Bulat',
    'Aljabar Dasar',
    'Persamaan Linear',
  ]);
});

test('per-meeting JP helpers resize cleanly and apply 3+2, 2+3, and uniform patterns', () => {
  assert.deepEqual(applyJpPattern(4, '3_2'), [3, 2, 3, 2]);
  assert.deepEqual(applyJpPattern(4, '2_3'), [2, 3, 2, 3]);
  assert.deepEqual(applyJpPattern(3, 'uniform_2'), [2, 2, 2]);
  assert.deepEqual(applyJpPattern(3, 'uniform_3'), [3, 3, 3]);

  // Growing preserves existing entries and continues active pattern
  assert.deepEqual(resizeJpPerMeeting([3, 2], 4, '3_2'), [3, 2, 3, 2]);
  // Shrinking trims tail while keeping earlier entries
  assert.deepEqual(resizeJpPerMeeting([3, 2, 4, 2], 2, 'custom'), [3, 2]);
  // Sum calculation
  assert.equal(sumJpPerMeeting([3, 2]), 5);
});

test('extractMeetingJp reads allocated_jp or parses alokasi_waktu text', () => {
  const withDirect = {
    metadata_sesi: { allocated_jp: 3, alokasi_waktu: '3 JP (120 menit)' },
  } as GeneratedMeetingResponse;
  const fromText = {
    metadata_sesi: { alokasi_waktu: '2 JP (80 menit)' },
  } as GeneratedMeetingResponse;

  assert.equal(extractMeetingJp(withDirect), 3);
  assert.equal(extractMeetingJp(fromText), 2);
});

test('rebalanceReadiness always sums to exactly 100', () => {
  const next = rebalanceReadiness(
    { needs_scaffolding: 25, on_track: 55, ready_for_challenge: 20 },
    'needs_scaffolding',
    40,
  );
  assert.equal(
    next.needs_scaffolding + next.on_track + next.ready_for_challenge,
    100,
  );
  assert.equal(next.needs_scaffolding, 40);
});

test('calculateTotalMinutes computes JP * minutes safely', () => {
  assert.equal(calculateTotalMinutes(3, 40), 120);
  assert.equal(calculateTotalMinutes(2, 45), 90);
});

test('filename builders produce exact RPPM single and multi-meeting patterns', () => {
  const sample = {
    identitas_terkunci: {
      full_name: 'Rina',
      nip_type: 'NIPPPK',
      nip: '1991',
      subject_area: 'IPA',
      school_name: 'SMPN 1',
      principal_name: 'Drs. Budi',
      principal_nip_type: 'NIP',
      principal_nip: '1970',
    },
    metadata_sesi: {
      kelas: 'VIII-A',
      jumlah_murid: 32,
      alokasi_waktu: '2 JP (80 menit)',
      tanggal_dibuat: '12 Juli 2026',
      tahun_ajaran: '2026/2027',
      semester: 'Ganjil',
      bab: 'Teorema Pythagoras',
      pertemuan_ke: 2,
      total_pertemuan: 3,
    },
    perangkat: {
      subtopik_pertemuan: 'Pembuktian Segitiga Siku-Siku',
    },
  } as GeneratedMeetingResponse;

  assert.equal(
    buildSingleMeetingFilename(sample),
    'RPPM_Pertemuan_2_Teorema_Pythagoras_VIII-A.docx',
  );
  assert.equal(
    buildAllMeetingsFilename([sample, sample, sample]),
    'Paket_RPPM_3_Pertemuan_Teorema_Pythagoras_VIII-A.docx',
  );
});

test('normalizeMiskonsepsiItem and toDisplayText handle structured { miskonsepsi, cara_meluruskan } objects safely', () => {
  const objItem = {
    miskonsepsi: 'Murid mengira sisi miring selalu di kanan.',
    cara_meluruskan: 'Tunjukkan bahwa sisi miring selalu berhadapan dengan sudut 90 derajat.',
  };

  assert.deepEqual(normalizeMiskonsepsiItem(objItem), objItem);
  assert.deepEqual(normalizeMiskonsepsiItem('  Salah tanda negatif  '), {
    miskonsepsi: 'Salah tanda negatif',
  });
  assert.equal(
    toDisplayText(objItem),
    'Murid mengira sisi miring selalu di kanan. — Cara meluruskan: Tunjukkan bahwa sisi miring selalu berhadapan dengan sudut 90 derajat.',
  );
  assert.deepEqual(toDisplayList([objItem, 'Catatan biasa']), [
    'Murid mengira sisi miring selalu di kanan. — Cara meluruskan: Tunjukkan bahwa sisi miring selalu berhadapan dengan sudut 90 derajat.',
    'Catatan biasa',
  ]);
});

test('cleanItem strips doubled numbering, bullets, and LaTeX $ symbols', () => {
  assert.equal(cleanItem('1. 2) • - Hitung luas $a^2 + b^2 = c^2$'), 'Hitung luas a^2 + b^2 = c^2');
  assert.equal(cleanItem('• Membaca teks narasi dengan cermat'), 'Membaca teks narasi dengan cermat');
  assert.equal(cleanItem('  -  Bekerja dalam kelompok 4 murid  '), 'Bekerja dalam kelompok 4 murid');
});

test('toStringList normalizes arrays, newline-separated strings, and miskonsepsi objects cleanly', () => {
  assert.deepEqual(
    toStringList('1. Langkah pertama\n2. Langkah kedua\n• Langkah ketiga'),
    ['Langkah pertama', 'Langkah kedua', 'Langkah ketiga'],
  );
  assert.deepEqual(
    toStringList([
      {
        miskonsepsi: 'Murid keliru menentukan sisi miring.',
        cara_meluruskan: 'Gunakan warna berbeda pada sisi di depan sudut $90^\\circ$.',
      },
      '2. Lupa menarik akar kuadrat',
    ]),
    [
      'Murid keliru menentukan sisi miring. — Cara meluruskan: Gunakan warna berbeda pada sisi di depan sudut 90^\\circ.',
      'Lupa menarik akar kuadrat',
    ],
  );
});

test('buildFullChapterRppmFilename and buildLkmOnlyFilename match official 1-Bab naming', () => {
  const header = {
    identitas_terkunci: {
      full_name: 'Rina',
      nip_type: 'NIPPPK',
      nip: '1991',
      subject_area: 'Matematika',
      school_name: 'SMPN 1',
      principal_name: 'Drs. Budi',
      principal_nip_type: 'NIP',
      principal_nip: '1970',
    },
    metadata_bab: {
      kelas: 'VIII-A',
      bab: 'Teorema Pythagoras',
      cp_text: 'CP',
      total_pertemuan: 2,
      total_jp: 5,
      jp_per_meeting: [3, 2],
      alokasi_waktu_ringkas: '5 JP (2 kali pertemuan)',
      rincian_jp: 'Pertemuan 1: 3 JP, Pertemuan 2: 2 JP',
      tahun_ajaran: '2026/2027',
      semester: 'Genap',
      tanggal_dibuat: '14 Juli 2026',
    },
    kerangka_bab: {},
  } as GenerateRppmHeaderResponse;

  assert.equal(
    buildFullChapterRppmFilename(header, []),
    'RPPM_1_Bab_Teorema_Pythagoras_VIII-A.docx',
  );
  assert.equal(
    buildLkmOnlyFilename(header, []),
    'Lampiran_LKM_Teorema_Pythagoras_VIII-A.docx',
  );
});

test('extractAnnualGradeRef skips exam-only rows and collects matching ATP TP lists', () => {
  const annualResp = {
    identitas_terkunci: {
      full_name: 'Rina',
      nip_type: 'NIPPPK',
      nip: '1991',
      subject_area: 'Matematika',
      school_name: 'SMPN 1',
      principal_name: 'Drs. Budi',
      principal_nip_type: 'NIP',
      principal_nip: '1970',
    },
    metadata_tahunan: {
      kelas: 'Kelas 8 (Fase D)',
      grade_level: 8,
      tahun_ajaran: '2026/2027',
      jp_per_minggu: 5,
      pekan_efektif_ganjil: 18,
      pekan_efektif_genap: 16,
      total_jp_ganjil: 90,
      total_jp_genap: 80,
      total_jp_tahun: 170,
      tanggal_dibuat: '14 Juli 2026',
    },
    dokumen: {
      pemetaan_atp: [
        {
          kode_tp: '8.1.1',
          semester: 'Ganjil',
          bab: 'Bab 1: Pola Bilangan',
          elemen: 'Aljabar',
          tujuan_pembelajaran: 'Murid menentukan suku ke-n pada pola bilangan.',
          materi_pokok: 'Barisan bilangan',
          alokasi_jp: 15,
          dimensi_profil_lulusan: ['Penalaran Kritis'],
        },
        {
          kode_tp: '8.1.2',
          semester: 'Ganjil',
          bab: 'Pola Bilangan',
          elemen: 'Aljabar',
          tujuan_pembelajaran: 'Murid menyelesaikan masalah kontekstual pola bilangan.',
          materi_pokok: 'Aplikasi pola',
          alokasi_jp: 10,
          dimensi_profil_lulusan: ['Kreativitas'],
        },
        {
          kode_tp: '8.2.1',
          semester: 'Genap',
          bab: 'Bab 2: Teorema Pythagoras',
          elemen: 'Geometri',
          tujuan_pembelajaran: 'Murid membuktikan Teorema Pythagoras dengan model luas persegi.',
          materi_pokok: 'Teorema Pythagoras',
          alokasi_jp: 18,
          dimensi_profil_lulusan: ['Penalaran Kritis'],
        },
      ],
      prota: [
        {
          semester: 'Ganjil',
          bab: 'Bab 1: Pola Bilangan',
          kode_tp_terkait: '8.1.1 - 8.1.2',
          ringkasan_materi: 'Pola bilangan',
          alokasi_jp: 25,
          keterangan: '',
        },
        {
          semester: 'Ganjil',
          bab: 'Sumatif Tengah Semester (STS)',
          kode_tp_terkait: '-',
          ringkasan_materi: 'Evaluasi',
          alokasi_jp: 5,
          keterangan: '',
        },
        {
          semester: 'Ganjil',
          bab: 'SAS Semester Ganjil',
          kode_tp_terkait: '-',
          ringkasan_materi: 'Evaluasi',
          alokasi_jp: 5,
          keterangan: '',
        },
        {
          semester: 'Genap',
          bab: 'Bab 2: Teorema Pythagoras',
          kode_tp_terkait: '8.2.1',
          ringkasan_materi: 'Segitiga siku-siku',
          alokasi_jp: 18,
          keterangan: '',
        },
      ],
    },
  } as GenerateAnnualPlanResponse;

  assert.equal(isExamOnlyProtaRow('Sumatif Tengah Semester (STS)'), true);
  assert.equal(isExamOnlyProtaRow('SAS Semester Ganjil'), true);
  assert.equal(isExamOnlyProtaRow('Bab 1: Pola Bilangan'), false);

  const gradeRef = extractAnnualGradeRef(annualResp);
  assert.equal(gradeRef.grade_level, 8);
  assert.equal(gradeRef.jp_per_week, 5);
  assert.equal(gradeRef.tahun_ajaran, '2026/2027');
  assert.equal(gradeRef.chapters.length, 2);
  assert.equal(gradeRef.chapters[0].bab, 'Bab 1: Pola Bilangan');
  assert.equal(gradeRef.chapters[0].total_jp, 25);
  assert.equal(gradeRef.chapters[0].tp_list.length, 2);
  assert.equal(gradeRef.chapters[1].bab, 'Bab 2: Teorema Pythagoras');
  assert.equal(gradeRef.chapters[1].total_jp, 18);
  assert.equal(gradeRef.chapters[1].tp_list.length, 1);

  // normalizeSchoolProfile must preserve annual_plan_refs
  const profileWithRefs: SchoolProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    annual_plan_refs: { '8': gradeRef },
  };
  const normalized = normalizeSchoolProfile(profileWithRefs);
  assert.ok(normalized.annual_plan_refs?.['8']);
  assert.equal(normalized.annual_plan_refs?.['8'].chapters.length, 2);
});

test('findChapterRef matches by exact, prefix-stripped, and includes priority', () => {
  const profile: SchoolProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    annual_plan_refs: {
      '8': {
        grade_level: 8,
        tahun_ajaran: '2026/2027',
        jp_per_week: 5,
        updated_at: '2026-07-14T00:00:00.000Z',
        chapters: [
          {
            bab: 'Bab 1: Pola Bilangan',
            semester: 'Ganjil',
            total_jp: 25,
            tp_list: ['TP 1', 'TP 2'],
          },
          {
            bab: 'Tema 2: Sistem Persamaan Linear Dua Variabel',
            semester: 'Ganjil',
            total_jp: 20,
            tp_list: ['TP SPLDV'],
          },
        ],
      },
    },
  };

  // Exact
  const exact = findChapterRef(8, 'Bab 1: Pola Bilangan', profile);
  assert.equal(exact?.total_jp, 25);
  assert.equal(exact?.jp_per_week, 5);

  // Prefix-stripped match (different prefix wording)
  const stripped = findChapterRef(8, 'Topik I:   Pola   Bilangan', profile);
  assert.equal(stripped?.total_jp, 25);

  // Substring / includes match
  const partial = findChapterRef(8, 'Persamaan Linear Dua Variabel', profile);
  assert.equal(partial?.total_jp, 20);
  assert.deepEqual(partial?.tp_list, ['TP SPLDV']);

  // Missing grade returns null
  assert.equal(findChapterRef(7, 'Bab 1: Pola Bilangan', profile), null);
});

test('distributeJpToMeetings and computeRecommendedMeetings match all documented patterns', () => {
  assert.equal(computeRecommendedMeetings(25, 5), 5);
  assert.equal(computeRecommendedMeetings(18, 4), 5);
  assert.equal(computeRecommendedMeetings(60, 2), 10);

  // Contoh 1: 25 JP, 5 pertemuan -> [5, 5, 5, 5, 5]
  assert.deepEqual(distributeJpToMeetings(25, 5), [5, 5, 5, 5, 5]);
  // Contoh 2: 18 JP, 5 pertemuan -> [4, 4, 4, 4, 2]
  assert.deepEqual(distributeJpToMeetings(18, 5), [4, 4, 4, 4, 2]);
  // Contoh 3: 3+2 auto-split for 25 JP -> 10 meetings [3,2,3,2,3,2,3,2,3,2]
  assert.deepEqual(
    distributeJpToMeetings(25, undefined, '3+2'),
    [3, 2, 3, 2, 3, 2, 3, 2, 3, 2],
  );
  // 15 JP -> 6 meetings [3,2,3,2,3,2]
  assert.deepEqual(distributeJpToMeetings(15, undefined, '3+2'), [3, 2, 3, 2, 3, 2]);
  // Contoh 4: 2+3 auto-split for 25 JP -> 10 meetings [2,3,2,3,2,3,2,3,2,3]
  assert.deepEqual(
    distributeJpToMeetings(25, undefined, '2+3'),
    [2, 3, 2, 3, 2, 3, 2, 3, 2, 3],
  );
  // Sum invariant for proportional distribution
  const dist16 = distributeJpToMeetings(16, 5);
  assert.equal(dist16.length, 5);
  assert.equal(
    dist16.reduce((a, b) => a + b, 0),
    16,
  );
  assert.ok(dist16.every((jp) => jp >= 1 && jp <= 12));
});

test('needsTeacherOnboarding, getSavedJpPerWeek, and mergeSchoolProfilePreservingMeta protect all metadata', () => {
  assert.equal(needsTeacherOnboarding(DEFAULT_SCHOOL_PROFILE), true);
  assert.equal(getSavedJpPerWeek(DEFAULT_SCHOOL_PROFILE), 4);

  const confirmed = mergeSchoolProfilePreservingMeta(DEFAULT_SCHOOL_PROFILE, {
    default_jp_per_week: 5,
    onboarding_confirmed: true,
    annual_plan_refs: {
      '8': {
        grade_level: 8,
        tahun_ajaran: '2026/2027',
        jp_per_week: 5,
        updated_at: '2026-07-14T00:00:00.000Z',
        chapters: [
          {
            bab: 'Bab 1: Pola Bilangan',
            semester: 'Ganjil',
            total_jp: 25,
            tp_list: ['TP 1'],
          },
        ],
      },
    },
  });

  assert.equal(needsTeacherOnboarding(confirmed), false);
  assert.equal(getSavedJpPerWeek(confirmed), 5);

  // Updating school infrastructure/environment must NOT wipe onboarding_confirmed, default_jp_per_week, or annual_plan_refs
  const afterSaranaSave = mergeSchoolProfilePreservingMeta(confirmed, {
    environment: {
      ...confirmed.environment,
      local_wisdom_notes: 'Dekat sentra batik',
    },
  });
  assert.equal(afterSaranaSave.onboarding_confirmed, true);
  assert.equal(afterSaranaSave.default_jp_per_week, 5);
  assert.equal(afterSaranaSave.annual_plan_refs?.['8']?.chapters.length, 1);
  assert.equal(afterSaranaSave.environment.local_wisdom_notes, 'Dekat sentra batik');
});

test('findChapterRef strips trailing parenthetical element suffixes and preserves priority matching', () => {
  const profile: SchoolProfile = {
    ...DEFAULT_SCHOOL_PROFILE,
    annual_plan_refs: {
      '8': {
        grade_level: 8,
        tahun_ajaran: '2026/2027',
        jp_per_week: 5,
        updated_at: '2026-07-14T00:00:00.000Z',
        chapters: [
          {
            bab: 'Bab 4: Teorema Pythagoras (Geometri)',
            semester: 'Genap',
            total_jp: 25,
            tp_list: ['Membuktikan Teorema Pythagoras'],
          },
          {
            bab: 'Wulangan 2: Teks Pawarta',
            semester: 'Genap',
            total_jp: 12,
            tp_list: ['Menyusun teks pawarta'],
          },
        ],
      },
    },
  };

  // Dropdown has trailing element suffix, ATP has suffix or no suffix
  const withSuffix = findChapterRef(8, 'Bab 4: Teorema Pythagoras (Pengukuran)', profile);
  assert.equal(withSuffix?.total_jp, 25);

  const withoutPrefix = findChapterRef(8, 'Teorema Pythagoras (Geometri)', profile);
  assert.equal(withoutPrefix?.total_jp, 25);

  const wulanganMatch = findChapterRef(8, 'Bab 2: Teks Pawarta (Menulis)', profile);
  assert.equal(wulanganMatch?.total_jp, 12);

  // Ensure exam-only detection still catches parenthetical acronyms like (STS)/(PAS)
  assert.equal(isExamOnlyProtaRow('Evaluasi Tengah (STS)'), true);
  assert.equal(isExamOnlyProtaRow('Penilaian Akhir (PAS)'), true);
});

test('predictChapterTargetJP matches Matematika Kelas 8 Genap example and handles Ganjil, suffixes, and fallbacks', () => {
  const curriculum: CurriculumMasterItem[] = [
    {
      id: 'cp-8-ganjil',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Ganjil',
      elemen: 'Aljabar',
      cp_text: 'CP Ganjil',
      chapters: ['Bab 1: Pola Bilangan', 'Bab 2: Koordinat Kartesius', 'Bab 3: Relasi dan Fungsi'],
    },
    {
      id: 'cp-8-genap-1',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Genap',
      elemen: 'Geometri',
      cp_text: 'CP Genap Geometri',
      chapters: ['Bab 4: Teorema Pythagoras', 'Bab 5: Lingkaran'],
    },
    {
      id: 'cp-8-genap-2',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Genap',
      elemen: 'Pengukuran',
      cp_text: 'CP Genap Pengukuran',
      chapters: ['Bab 6: Bangun Ruang Sisi Datar'],
    },
  ];

  // Prompt verification example: Genap (14 learning weeks), 3 chapters, 5 JP/week
  // Bab 4 (idx 0) -> 5 weeks = 25 JP
  const pred1 = predictChapterTargetJP(8, 'Bab 4: Teorema Pythagoras', curriculum, 'Genap', 5);
  assert.deepEqual(pred1, {
    total_jp: 25,
    weeks: 5,
    total_chapters: 3,
    learning_weeks: 14,
    source: 'prediksi_master',
  });

  // Bab 5 (idx 1) -> 5 weeks = 25 JP
  const pred2 = predictChapterTargetJP(8, 'Bab 5: Lingkaran (Geometri)', curriculum, 'Genap', 5);
  assert.deepEqual(pred2, {
    total_jp: 25,
    weeks: 5,
    total_chapters: 3,
    learning_weeks: 14,
    source: 'prediksi_master',
  });

  // Bab 6 (idx 2) -> 4 weeks = 20 JP
  const pred3 = predictChapterTargetJP(
    8,
    'Bab 6: Bangun Ruang Sisi Datar (Pengukuran)',
    curriculum,
    'Genap',
    5,
  );
  assert.deepEqual(pred3, {
    total_jp: 20,
    weeks: 4,
    total_chapters: 3,
    learning_weeks: 14,
    source: 'prediksi_master',
  });

  // Ganjil (16 learning weeks), 3 chapters, 4 JP/week -> 6, 5, 5 weeks -> 24, 20, 20 JP
  const predGanjil1 = predictChapterTargetJP(8, 'Bab 1: Pola Bilangan', curriculum, 'Ganjil', 4);
  const predGanjil2 = predictChapterTargetJP(8, 'Bab 2: Koordinat Kartesius', curriculum, 'Ganjil', 4);
  assert.equal(predGanjil1.total_jp, 24);
  assert.equal(predGanjil1.weeks, 6);
  assert.equal(predGanjil1.learning_weeks, 16);
  assert.equal(predGanjil2.total_jp, 20);
  assert.equal(predGanjil2.weeks, 5);

  // Unknown chapter defaults to index 0 and respects minimum baseJp
  const fallback = predictChapterTargetJP(8, 'Bab Tidak Dikenal', curriculum, 'Genap', 5);
  assert.equal(fallback.total_jp, 25);
  assert.equal(fallback.weeks, 5);
  assert.equal(fallback.total_jp % 5, 0);
});

test('normalizeIdentitas, getDefaultJpForSubject, getUniqueCurriculumSubjects, and anonymous filenames work cleanly', () => {
  const anon = normalizeIdentitas({
    subject_area: 'IPA',
    is_anonymous: true,
  });
  assert.equal(anon.is_anonymous, true);
  assert.equal(anon.subject_area, 'IPA');

  const normal = normalizeIdentitas({
    full_name: 'Budi',
    subject_area: 'IPA',
  });
  assert.equal(normal.is_anonymous, undefined);

  assert.equal(getDefaultJpForSubject('Matematika'), 5);
  assert.equal(getDefaultJpForSubject('IPA'), 5);
  assert.equal(getDefaultJpForSubject('Bahasa Indonesia'), 5);
  assert.equal(getDefaultJpForSubject('IPS'), 4);
  assert.equal(getDefaultJpForSubject('Bahasa Inggris'), 4);

  const unique = getUniqueCurriculumSubjects([
    {
      id: '1',
      subject_area: 'IPS',
      grade_level: 7,
      semester: 'Ganjil',
      elemen: 'Ekonomi',
      cp_text: 'CP',
      chapters: ['Bab 1'],
    },
    {
      id: '2',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Ganjil',
      elemen: 'Aljabar',
      cp_text: 'CP',
      chapters: ['Bab 1'],
    },
    {
      id: '3',
      subject_area: 'IPS',
      grade_level: 8,
      semester: 'Genap',
      elemen: 'Sejarah',
      cp_text: 'CP',
      chapters: ['Bab 2'],
    },
  ]);
  assert.deepEqual(unique, ['IPS', 'Matematika']);
  assert.ok(getUniqueCurriculumSubjects([]).includes('Matematika'));

  const anonHeader = {
    identitas_terkunci: {
      full_name: '',
      nip_type: 'NIP',
      nip: '',
      subject_area: 'Matematika',
      school_name: '',
      principal_name: '',
      principal_nip_type: 'NIP',
      principal_nip: '',
      is_anonymous: true,
    },
    metadata_bab: {
      kelas: 'Kelas 8',
      grade_level: 8,
      bab: 'Teorema Pythagoras',
      cp_text: 'CP',
      total_pertemuan: 2,
      total_jp: 5,
      jp_per_meeting: [3, 2],
      alokasi_waktu_ringkas: '5 JP (2 kali pertemuan)',
      rincian_jp: 'Pertemuan 1: 3 JP, Pertemuan 2: 2 JP',
      tahun_ajaran: '2026/2027',
      semester: 'Genap',
      tanggal_dibuat: '14 Juli 2026',
    },
    kerangka_bab: {},
  } as GenerateRppmHeaderResponse;

  assert.equal(
    buildFullChapterRppmFilename(anonHeader, []),
    'RPPM_1_Bab_Matematika_Teorema_Pythagoras_Kelas_8.docx',
  );
  assert.equal(
    buildLkmOnlyFilename(anonHeader, []),
    'Lampiran_LKM_Matematika_Teorema_Pythagoras_Kelas_8.docx',
  );
});

test('parseElementBadges splits comma-separated elements cleanly and deduplicates', () => {
  assert.deepEqual(
    parseElementBadges('Bilangan, Aljabar, Pengukuran, Geometri, Analisis Data dan Peluang'),
    ['Bilangan', 'Aljabar', 'Pengukuran', 'Geometri', 'Analisis Data dan Peluang'],
  );
  assert.deepEqual(parseElementBadges('  Menyimak , Membaca , menyimak , '), [
    'Menyimak',
    'Membaca',
  ]);
  assert.deepEqual(parseElementBadges(''), []);
  assert.deepEqual(parseElementBadges(undefined), []);
});

test('formatCpDisplayText inserts line breaks before numbered elements and discipline markers without breaking decimals', () => {
  const inlineNumbered =
    '1. Bilangan: Murid dapat mengoperasikan bilangan rasional termasuk 3.5 dan pecahan. 2. Aljabar: Murid dapat menyelesaikan persamaan linear. 3. Geometri: Murid dapat membuktikan Teorema Pythagoras.';
  assert.equal(
    formatCpDisplayText(inlineNumbered),
    [
      '1. Bilangan: Murid dapat mengoperasikan bilangan rasional termasuk 3.5 dan pecahan.',
      '2. Aljabar: Murid dapat menyelesaikan persamaan linear.',
      '3. Geometri: Murid dapat membuktikan Teorema Pythagoras.',
    ].join('\n'),
  );

  const seniText =
    '[Seni Rupa] Murid mampu menggambar perspektif. [Seni Musik] Murid mampu memainkan pola ritme. [Seni Tari] Murid mampu merangkai gerak. [Seni Teater] Murid mampu memerankan tokoh.';
  assert.equal(
    formatCpDisplayText(seniText),
    [
      '[Seni Rupa] Murid mampu menggambar perspektif.',
      '[Seni Musik] Murid mampu memainkan pola ritme.',
      '[Seni Tari] Murid mampu merangkai gerak.',
      '[Seni Teater] Murid mampu memerankan tokoh.',
    ].join('\n'),
  );

  const alreadyMultiline = '1. Pemahaman IPA: Penjelasan.\n2. Keterampilan Proses: Mengamati.';
  assert.equal(formatCpDisplayText(alreadyMultiline), alreadyMultiline);
});

test('curriculum edition helpers normalize, label, filter by edition with fallback, and preserve metadata', () => {
  assert.equal(normalizeCurriculumEdition('cp_baru'), 'cp_baru');
  assert.equal(normalizeCurriculumEdition('cp_lama'), 'cp_lama');
  assert.equal(normalizeCurriculumEdition('CP_LAMA'), 'cp_lama');
  assert.equal(normalizeCurriculumEdition(undefined), 'cp_baru');
  assert.equal(normalizeCurriculumEdition('unknown'), 'cp_baru');

  assert.equal(getCurriculumEditionLabel('cp_baru'), 'CP Baru (2023–2026)');
  assert.equal(getCurriculumEditionLabel('cp_lama'), 'CP Lama (2021)');
  assert.equal(getCurriculumEditionShortLabel('cp_baru'), 'CP Baru');
  assert.equal(getCurriculumEditionShortLabel('cp_lama'), 'CP Lama');

  const items: CurriculumMasterItem[] = [
    {
      id: 'ipa-baru-8',
      subject_area: 'IPA',
      grade_level: 8,
      semester: 'Ganjil',
      curriculum_edition: 'cp_baru',
      elemen: 'Pemahaman IPA',
      cp_text: 'CP IPA Baru',
      chapters: ['Bab 4. Tekanan pada Zat dan Penerapannya'],
    },
    {
      id: 'ipa-lama-8',
      subject_area: 'IPA',
      grade_level: 8,
      semester: 'Ganjil',
      curriculum_edition: 'cp_lama',
      elemen: 'Pemahaman IPA',
      cp_text: 'CP IPA Lama',
      chapters: ['Bab 1. Pengenalan Sel', 'Bab 2. Struktur dan Fungsi Tubuh Makhluk Hidup'],
    },
    {
      id: 'mtk-baru-8',
      subject_area: 'Matematika',
      grade_level: 8,
      semester: 'Ganjil',
      elemen: 'Aljabar',
      cp_text: 'CP MTK',
      chapters: ['Bab 1. Bilangan Berpangkat'],
    },
  ];

  // Exact match per subject & edition
  const ipaBaru = filterCurriculumByEdition(items, 'cp_baru', 'IPA');
  assert.equal(ipaBaru.length, 1);
  assert.equal(ipaBaru[0].id, 'ipa-baru-8');

  const ipaLama = filterCurriculumByEdition(items, 'cp_lama', 'IPA');
  assert.equal(ipaLama.length, 1);
  assert.equal(ipaLama[0].id, 'ipa-lama-8');

  // Fallback to available items for subject when chosen edition has none
  const mtkLamaFallback = filterCurriculumByEdition(items, 'cp_lama', 'Matematika');
  assert.equal(mtkLamaFallback.length, 1);
  assert.equal(mtkLamaFallback[0].id, 'mtk-baru-8');

  // SchoolProfile preserves curriculum_edition across merges
  const merged = mergeSchoolProfilePreservingMeta(
    { ...DEFAULT_SCHOOL_PROFILE, curriculum_edition: 'cp_lama', default_jp_per_week: 5 },
    { onboarding_confirmed: true },
  );
  assert.equal(merged.curriculum_edition, 'cp_lama');
  assert.equal(merged.default_jp_per_week, 5);
  assert.equal(merged.onboarding_confirmed, true);
});

test('print place & date helpers format Indonesian signature line accurately without timezone shift', () => {
  assert.equal(normalizePrintCity('  Kota Pasuruan,  '), 'Kota Pasuruan');
  assert.equal(normalizePrintCity('Kabupaten   Malang,,'), 'Kabupaten Malang');
  assert.equal(normalizePrintCity(undefined), '');

  assert.equal(normalizePrintDateIso('2027-01-02'), '2027-01-02');
  assert.equal(normalizePrintDateIso('2028-02-29'), '2028-02-29'); // leap year valid
  assert.equal(normalizePrintDateIso('2027-02-29'), ''); // non-leap year invalid
  assert.equal(normalizePrintDateIso('02/01/2027'), '');

  assert.equal(formatIndonesianDateFromIso('2027-01-02'), '2 Januari 2027');
  assert.equal(formatIndonesianDateFromIso('2026-08-17'), '17 Agustus 2026');
  assert.equal(formatIndonesianDateFromIso('2026-12-30'), '30 Desember 2026');

  // City + custom date (exact user example)
  assert.equal(
    formatSignaturePlaceAndDate({ print_city: 'Kota Pasuruan', print_date: '2027-01-02' }),
    'Kota Pasuruan, 2 Januari 2027',
  );

  // City + blank date -> combines with fallback date and prevents duplicated city prefix
  assert.equal(
    formatSignaturePlaceAndDate({ print_city: 'Kota Pasuruan', print_date: '' }, '15 Juli 2026'),
    'Kota Pasuruan, 15 Juli 2026',
  );
  assert.equal(
    formatSignaturePlaceAndDate(
      { print_city: 'Kota Pasuruan', print_date: '' },
      'Surabaya, 15 Juli 2026',
    ),
    'Kota Pasuruan, 15 Juli 2026',
  );

  // Blank city + custom date
  assert.equal(
    formatSignaturePlaceAndDate({ print_city: '', print_date: '2027-01-02' }),
    '2 Januari 2027',
  );

  // Both blank -> fallbackDate or fixed now date
  assert.equal(formatSignaturePlaceAndDate({}, '14 Juli 2026'), '14 Juli 2026');
  assert.equal(
    formatSignaturePlaceAndDate({}, '', new Date(2027, 0, 2)),
    '2 Januari 2027',
  );
});

test('SchoolProfile preserves and clears print_city and print_date across merges', () => {
  const saved = normalizeSchoolProfile({
    ...DEFAULT_SCHOOL_PROFILE,
    print_city: 'Kota Pasuruan, ',
    print_date: '2027-01-02',
    default_jp_per_week: 5,
  });
  assert.equal(saved.print_city, 'Kota Pasuruan');
  assert.equal(saved.print_date, '2027-01-02');

  // Unrelated patch preserves print_city & print_date
  const afterEditionChange = mergeSchoolProfilePreservingMeta(saved, {
    curriculum_edition: 'cp_lama',
  });
  assert.equal(afterEditionChange.print_city, 'Kota Pasuruan');
  assert.equal(afterEditionChange.print_date, '2027-01-02');
  assert.equal(afterEditionChange.curriculum_edition, 'cp_lama');

  // Explicit empty string clears print_city & print_date cleanly
  const cleared = mergeSchoolProfilePreservingMeta(afterEditionChange, {
    print_city: '',
    print_date: '',
  });
  assert.equal(cleared.print_city, undefined);
  assert.equal(cleared.print_date, undefined);
  assert.equal(cleared.default_jp_per_week, 5);
});







