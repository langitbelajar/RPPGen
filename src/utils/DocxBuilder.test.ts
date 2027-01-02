import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import { Packer } from 'docx';
import {
  buildAllMeetingsDocument,
  buildFullChapterRppmDocument,
  buildLkmOnlyDocument,
  buildSingleMeetingDocument,
} from './DocxBuilder';
import type {
  GenerateRppmHeaderResponse,
  GeneratedMeetingResponse,
} from '../types';

function makeSampleMeeting(pertemuanKe: number, totalPertemuan: number): GeneratedMeetingResponse {
  return {
    success: true,
    identitas_terkunci: {
      full_name: 'Dewi Kartika, S.Pd.',
      nip_type: 'NIPPPK',
      nip: '199105122022212004',
      subject_area: 'Matematika',
      school_name: 'SMP Negeri 2 Harapan',
      principal_name: 'H. Ahmad Fauzi, M.Pd.',
      principal_nip_type: 'NIP',
      principal_nip: '197103081998021002',
    },
    metadata_sesi: {
      kelas: 'VIII-B',
      jumlah_murid: 30,
      alokasi_waktu: '3 JP (120 menit)',
      tanggal_dibuat: '14 Juli 2026',
      tahun_ajaran: '2026/2027',
      semester: 'Ganjil',
      bab: 'Teorema Pythagoras',
      pertemuan_ke: pertemuanKe,
      total_pertemuan: totalPertemuan,
    },
    perangkat: {
      judul_perangkat: 'RPPM Teorema Pythagoras',
      subtopik_pertemuan: `Subtopik Pertemuan ${pertemuanKe}`,
      ringkasan_materi_pertemuan: `Ringkasan materi pertemuan ke-${pertemuanKe}`,
      tujuan_pembelajaran: ['Murid mampu menerapkan teorema Pythagoras dalam konteks nyata.'],
      dimensi_profil_lulusan: ['Penalaran Kritis', 'Kolaborasi'],
      praktik_pedagogis: {
        model_atau_metode: 'Problem Based Learning',
        lingkungan_belajar: 'Ruang kelas dan halaman sekolah',
        media_dan_bahan: ['Pita ukur', 'Kertas berpetak'],
      },
      pertanyaan_pemantik: ['Bagaimana menghitung panjang lintasan diagonal lapangan?'],
      langkah_pembelajaran: {
        pembukaan: {
          durasi_menit: 15,
          aktivitas_resmi: ['Salam, doa, dan apersepsi segitiga siku-siku.'],
          skrip_aksi_guru: ['Tunjukkan foto atap rumah di sekitar sekolah.'],
        },
        inti_memahami: {
          durasi_menit: 35,
          prinsip_belajar: 'Berkesadaran',
          aktivitas_resmi: ['Murid menelaah hubungan luas persegi pada sisi segitiga.'],
          skrip_aksi_guru: ['Pandu kelompok yang membutuhkan bantuan bertahap.'],
        },
        inti_mengaplikasi: {
          durasi_menit: 50,
          prinsip_belajar: 'Bermakna',
          aktivitas_resmi: ['Murid mengerjakan LKM pengukuran diagonal.'],
          skrip_aksi_guru: ['Amati keterlibatan setiap murid di kelompok.'],
        },
        penutup_merefleksi: {
          durasi_menit: 20,
          aktivitas_resmi: ['Kesimpulan bersama dan umpan balik.'],
          pertanyaan_refleksi_murid: ['Apa hal baru yang paling mudah kamu pahami hari ini?'],
        },
      },
      diferensiasi_pembelajaran: {
        pendampingan: 'Gunakan kartu langkah tripel Pythagoras sederhana.',
        reguler: 'Selesaikan soal pengukuran diagonal taman sekolah.',
        pengayaan: 'Rancang jalur kabel terpendek antar dua gedung.',
      },
      lembar_kerja_murid: {
        judul_lkm: `LKM Pertemuan ${pertemuanKe}: Mengukur Diagonal`,
        petunjuk_singkat: ['Bekerja sama dengan kelompok beranggotakan 4 murid.'],
        studi_kasus_kontekstual: 'Sekolah akan memasang hiasan bendera melintang di lapangan.',
        tugas_dan_pertanyaan: [
          'Buat sketsa segitiga siku-siku dari lapangan.',
          'Hitung panjang tali diagonal yang dibutuhkan.',
        ],
      },
      asesmen: {
        teknik: 'Observasi dan tes tertulis',
        ceklis_observasi_cepat: [
          {
            indikator: 'Identifikasi sisi miring',
            mulai_berkembang: 'Masih keliru menentukan hipotenusa',
            cakap: 'Tepat menentukan sisi miring dan menghitung kuadrat',
            mahir: 'Tepat membuktikan dan memecahkan soal kontekstual',
          },
        ],
        soal_evaluasi_singkat: [
          {
            pertanyaan: 'Sebuah taman berukuran 6 m x 8 m. Berapa diagonalnya?',
            kunci_atau_pedoman: '10 meter',
          },
        ],
      },
      antisipasi_miskonsepsi: ['Murid mengira sisi miring selalu berada di kanan gambar.'],
      plan_b_darurat: 'Jika hujan, gunakan pengukuran ubin lantai kelas.',
    },
  };
}

test('buildSingleMeetingDocument generates a valid DOCX ZIP buffer', async () => {
  const doc = buildSingleMeetingDocument(makeSampleMeeting(1, 2));
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 2000, 'DOCX buffer should be non-trivial');
  assert.equal(buffer[0], 0x50, 'DOCX starts with PK zip signature (P)');
  assert.equal(buffer[1], 0x4b, 'DOCX starts with PK zip signature (K)');
});

test('buildAllMeetingsDocument combines multiple meetings and handles sparse/null fields safely', async () => {
  const m1 = makeSampleMeeting(1, 2);
  const m2 = makeSampleMeeting(2, 2);
  // Simulate sparse optional fields from backend
  m2.perangkat.antisipasi_miskonsepsi = [];
  m2.perangkat.asesmen.ceklis_observasi_cepat = [];
  const doc = buildAllMeetingsDocument([m1, m2]);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 3000, 'Combined multi-meeting DOCX should pack cleanly');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

test('buildAllMeetingsDocument preserves distinct alokasi_waktu per meeting (3 JP & 2 JP)', async () => {
  const m1 = makeSampleMeeting(1, 2);
  m1.metadata_sesi.allocated_jp = 3;
  m1.metadata_sesi.alokasi_waktu = '3 JP (120 menit)';

  const m2 = makeSampleMeeting(2, 2);
  m2.metadata_sesi.allocated_jp = 2;
  m2.metadata_sesi.alokasi_waktu = '2 JP (80 menit)';

  const doc = buildAllMeetingsDocument([m1, m2]);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 3000, 'Combined 3+2 JP DOCX should pack cleanly');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

test('buildSingleMeetingDocument handles structured { miskonsepsi, cara_meluruskan } objects cleanly', async () => {
  const m = makeSampleMeeting(1, 1);
  m.perangkat.antisipasi_miskonsepsi = [
    {
      miskonsepsi: 'Murid mengira sisi miring selalu berada di kanan gambar.',
      cara_meluruskan: 'Bimbing murid mencari sisi yang berhadapan langsung dengan sudut siku-siku.',
    },
    'Murid lupa menarik akar kuadrat pada langkah terakhir.',
  ];
  const doc = buildSingleMeetingDocument(m);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 2000, 'DOCX with structured miskonsepsi objects should pack cleanly');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

function makeSampleHeader(): GenerateRppmHeaderResponse {
  return {
    success: true,
    identitas_terkunci: {
      full_name: 'Dewi Kartika, S.Pd.',
      nip_type: 'NIPPPK',
      nip: '199105122022212004',
      subject_area: 'Matematika',
      school_name: 'SMP Negeri 2 Harapan',
      principal_name: 'H. Ahmad Fauzi, M.Pd.',
      principal_nip_type: 'NIP',
      principal_nip: '197103081998021002',
    },
    app_settings: {
      active_semester: 'Genap',
      academic_year: '2026/2027',
    },
    metadata_bab: {
      kelas: 'VIII-B',
      grade_level: 8,
      rombel: 'VIII-B',
      fase: 'D',
      jumlah_murid: 30,
      bab: 'Teorema Pythagoras',
      cp_text: 'Murid dapat membuktikan dan menerapkan Teorema Pythagoras dalam masalah nyata.',
      total_pertemuan: 2,
      total_jp: 5,
      jp_per_meeting: [3, 2],
      alokasi_waktu_ringkas: '5 JP (2 kali pertemuan)',
      rincian_jp: 'Pertemuan 1: 3 JP (120 menit), Pertemuan 2: 2 JP (80 menit)',
      tahun_ajaran: '2026/2027',
      semester: 'Genap',
      tanggal_dibuat: '14 Juli 2026',
    },
    kerangka_bab: {
      identifikasi_kesiapan_murid: {
        pengetahuan_awal: 'Murid sudah mengenal konsep kuadrat dan akar kuadrat.',
        minat: 'Murid menyukai pengukuran langsung di lapangan sekolah.',
        latar_belakang: 'Sebagian besar murid berasal dari lingkungan agraris dan UMKM.',
        kebutuhan_belajar: {
          visual: 'Diagram berwarna segitiga siku-siku.',
          auditori: 'Diskusi kelompok terstruktur.',
          kinestetik: 'Pengukuran langsung menggunakan pita ukur.',
        },
      },
      karakteristik_materi: {
        jenis_pengetahuan: {
          konseptual: 'Hubungan luas persegi pada sisi-sisi segitiga siku-siku.',
          prosedural: 'Langkah menghitung panjang sisi miring dan sisi tegak.',
        },
        relevansi_kehidupan_nyata: 'Menghitung panjang tangga dan diagonal taman sekolah.',
        tingkat_kesulitan: 'Sedang hingga menantang pada pemecahan masalah 3D.',
        struktur_materi: 'Pembuktian -> Tripel Pythagoras -> Aplikasi Kontekstual.',
        integrasi_nilai_karakter: [
          { nilai: 'Ketelitian', deskripsi: 'Cermat memeriksa satuan dan hasil akar.' },
        ],
      },
      dimensi_profil_lulusan: [
        { dimensi: 'Penalaran Kritis', deskripsi: 'Menganalisis kebenaran sisi miring.' },
        { dimensi: 'Kolaborasi', deskripsi: 'Bekerja sama dalam tim pengukur.' },
      ],
      lintas_disiplin_ilmu: [
        { mata_pelajaran: 'IPA', keterkaitan: 'Menghitung resultan gaya tegak lurus.' },
      ],
      rencana_pertemuan: [
        {
          pertemuan_ke: 1,
          alokasi_jp: 3,
          topik_pertemuan: 'Pembuktian Teorema Pythagoras',
          tujuan_pembelajaran: 'Murid mampu membuktikan rumus $a^2 + b^2 = c^2$.',
        },
        {
          pertemuan_ke: 2,
          alokasi_jp: 2,
          topik_pertemuan: 'Aplikasi Pythagoras di Lingkungan Sekolah',
          tujuan_pembelajaran: 'Murid mampu menyelesaikan masalah nyata menggunakan Pythagoras.',
        },
      ],
      topik_pembelajaran_kontekstual: 'Merancang lintasan terpendek di halaman SMP Negeri 2 Harapan.',
      kerangka_pembelajaran: {
        praktik_pedagogis: {
          model_pembelajaran: 'Problem Based Learning',
          pendekatan_deep_learning: {
            mindful: 'Refleksi kesadaran langkah perhitungan.',
            meaningful: 'Pengukuran nyata taman sekolah.',
            joyful: 'Tantangan kelompok tebak tripel Pythagoras.',
          },
          metode_pembelajaran: 'Diskusi, eksplorasi, dan presentasi.',
          strategi_diferensiasi: {
            konten: 'Kartu rumus bertahap.',
            proses: 'Pendampingan kelompok kecil.',
            produk: 'Sketsa manual atau poster digital.',
          },
        },
        kemitraan_pembelajaran: {
          lingkungan_sekolah: 'Tukang kebun dan penjaga sekolah.',
          lingkungan_masyarakat: 'Pengrajin kayu sekitar sekolah.',
          mitra_pendukung: 'MGMP Matematika kabupaten.',
        },
        lingkungan_belajar: {
          ruang_fisik: 'Kelas VIII-B dan halaman sekolah.',
          ruang_virtual_atau_luring: 'Luring dengan LKM cetak.',
          budaya_belajar: 'Saling menghargai dan berani mencoba.',
        },
        pemanfaatan_digital: ['1. Kalkulator ilmiah untuk mengecek akar kuadrat.'],
      },
      asesmen_bab: {
        diagnostik: ['1. Kuis cepat kuadrat bilangan 1-15.'],
        formatif: ['• Observasi diskusi dan LKM tiap pertemuan.'],
        sumatif_non_tes: {
          produk_atau_proyek: 'Sketsa denah pengukuran diagonal taman sekolah.',
          praktik_atau_kinerja: 'Presentasi pembuktian segitiga siku-siku.',
        },
        soal_pilihan_ganda: [
          {
            pertanyaan: '1. Panjang sisi miring segitiga siku-siku dengan sisi 6 cm dan 8 cm adalah...',
            opsi: { A: '10 cm', B: '12 cm', C: '14 cm', D: '15 cm' },
            kunci: 'A',
            pembahasan: 'Akar dari $36 + 64 = 100$ adalah 10 cm.',
          },
        ],
        soal_uraian: [
          {
            pertanyaan: '1. Jelaskan cara membuktikan segitiga bersisi 5 cm, 12 cm, dan 13 cm adalah siku-siku!',
            pedoman_penskoran: 'Skor 10 jika membuktikan 5^2 + 12^2 = 13^2 dengan tepat.',
          },
        ],
      },
    },
    audit_warnings: ['Pastikan pita ukur tersedia untuk setiap kelompok.'],
  };
}

test('buildFullChapterRppmDocument packs a valid 1-Bab Utuh DOCX ZIP buffer', async () => {
  const header = makeSampleHeader();
  const m1 = makeSampleMeeting(1, 2);
  const m2 = makeSampleMeeting(2, 2);
  m1.metadata_sesi.allocated_jp = 3;
  m1.metadata_sesi.alokasi_waktu = '3 JP (120 menit)';
  m2.metadata_sesi.allocated_jp = 2;
  m2.metadata_sesi.alokasi_waktu = '2 JP (80 menit)';

  const doc = buildFullChapterRppmDocument(header, [m1, m2]);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 4000, 'Full chapter 1-Bab DOCX should be substantial');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

test('buildLkmOnlyDocument packs a valid LKM-only DOCX ZIP buffer', async () => {
  const header = makeSampleHeader();
  const m1 = makeSampleMeeting(1, 2);
  const m2 = makeSampleMeeting(2, 2);

  const doc = buildLkmOnlyDocument(header, [m1, m2]);
  const buffer = await Packer.toBuffer(doc);
  assert.ok(buffer.byteLength > 2500, 'LKM-only DOCX should pack cleanly');
  assert.equal(buffer[0], 0x50);
  assert.equal(buffer[1], 0x4b);
});

function extractDocxDocumentXml(zipBuffer: Buffer): string {
  // Parse ZIP local file headers to find word/document.xml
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

    // Handle data descriptor (flag bit 3) by locating next local header / central dir signature
    if (compSize === 0 && (zipBuffer.readUInt16LE(offset + 6) & 0x08) !== 0) {
      let scan = dataStart;
      while (scan + 4 <= zipBuffer.length) {
        const sig = zipBuffer.readUInt32LE(scan);
        if (sig === 0x08074b50) {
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
      // Skip optional 16-byte data descriptor (with signature 0x08074b50)
      if (zipBuffer.readUInt32LE(nextOffset) === 0x08074b50) {
        nextOffset += 16;
      } else {
        nextOffset += 12;
      }
    }
    offset = nextOffset;
  }
  throw new Error('word/document.xml not found in DOCX buffer');
}

test('anonymous mode strips all school, teacher, principal, NIP, and signature block from RPPM & LKM DOCX', async () => {
  const header = makeSampleHeader();
  header.identitas_terkunci.is_anonymous = true;
  header.kerangka_bab.topik_pembelajaran_kontekstual =
    'Merancang lintasan terpendek di lingkungan sekolah dan sekitarnya.';
  const m1 = makeSampleMeeting(1, 2);
  m1.identitas_terkunci.is_anonymous = true;
  const m2 = makeSampleMeeting(2, 2);
  m2.identitas_terkunci.is_anonymous = true;

  const fullBuf = await Packer.toBuffer(buildFullChapterRppmDocument(header, [m1, m2]));
  const fullXml = extractDocxDocumentXml(fullBuf);

  // Must NOT contain any identity or signature text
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
    'Nama Penyusun',
    'Disusun oleh',
  ]) {
    assert.equal(
      fullXml.includes(forbidden),
      false,
      `Anonymous RPPM DOCX must not include "${forbidden}"`,
    );
  }

  // Must include the 4-row anonymous identity labels & clean LKM footer
  assert.equal(fullXml.includes('Mata Pelajaran'), true);
  assert.equal(fullXml.includes('Kelas / Fase / Semester'), true);
  assert.equal(fullXml.includes('Alokasi Waktu'), true);
  assert.equal(fullXml.includes('Tahun Ajaran'), true);
  assert.equal(fullXml.includes('Tahun Pelajaran'), false);
  assert.equal(
    fullXml.includes('Matematika • Teorema Pythagoras • Tahun Ajaran 2026/2027 / Semester Genap'),
    true,
  );

  const lkmBuf = await Packer.toBuffer(buildLkmOnlyDocument(header, [m1]));
  const lkmXml = extractDocxDocumentXml(lkmBuf);
  assert.equal(lkmXml.includes('Dewi Kartika'), false);
  assert.equal(lkmXml.includes('SMP Negeri 2 Harapan'), false);
  assert.equal(lkmXml.includes('Disusun oleh'), false);

  // Control: non-anonymous teacher mode STILL preserves full identity and signature block
  const teacherHeader = makeSampleHeader();
  const teacherM1 = makeSampleMeeting(1, 1);
  const teacherBuf = await Packer.toBuffer(buildFullChapterRppmDocument(teacherHeader, [teacherM1]));
  const teacherXml = extractDocxDocumentXml(teacherBuf);
  assert.equal(teacherXml.includes('SMP Negeri 2 Harapan'), true);
  assert.equal(teacherXml.includes('Dewi Kartika, S.Pd.'), true);
  assert.equal(teacherXml.includes('Mengetahui,'), true);
  assert.equal(teacherXml.includes('NIPPPK. 199105122022212004'), true);
});

test('DocxBuilder prioritizes kerangka_bab.cp_fokus_bab, strips LaTeX $, and always prints all LKM tasks', async () => {
  const header = makeSampleHeader();
  header.metadata_bab.cp_text = 'RAW_UNFILTERED_CP_SHOULD_NOT_WIN';
  header.kerangka_bab.cp_fokus_bab = [
    'Pemahaman IPA: Menganalisis gelombang dan pemanfaatannya dalam kehidupan sehari-hari.',
    'Keterampilan Proses: Memproses, Menganalisis Data dan Informasi (mengolah data; murid menarik kesimpulan).',
  ].join('\n');
  header.kerangka_bab.karakteristik_materi = {
    ...header.kerangka_bab.karakteristik_materi,
    struktur_materi: 'Merumuskan fungsi $f(x) = ax + b$ dan grafiknya.',
  };

  const m1 = makeSampleMeeting(1, 2);
  (m1.perangkat.lembar_kerja_murid as unknown as Record<string, unknown>).tugas_dan_pertanyaan =
    '1. Tentukan rumus $f(x) = 2x + 5$ untuk $x = 3$. 2. Gambarkan grafik fungsi tersebut.';
  const m2 = makeSampleMeeting(2, 2);
  delete (m2.perangkat.lembar_kerja_murid as unknown as Record<string, unknown>).tugas_dan_pertanyaan;
  (m2.perangkat.lembar_kerja_murid as unknown as Record<string, unknown>).daftar_pertanyaan = [
    { nomor: 1, pertanyaan: 'Hitung nilai $y = 3x - 1$ saat $x = 4$.' },
    { nomor: 2, pertanyaan: 'Jelaskan arti gradien pada grafik.' },
  ];

  const buf = await Packer.toBuffer(buildFullChapterRppmDocument(header, [m1, m2]));
  const xml = extractDocxDocumentXml(buf);

  assert.equal(xml.includes('RAW_UNFILTERED_CP_SHOULD_NOT_WIN'), false);
  assert.equal(xml.includes('Pemahaman IPA:'), true);
  assert.equal(xml.includes('Menganalisis gelombang dan pemanfaatannya dalam kehidupan sehari-hari.'), true);
  assert.equal(xml.includes('Keterampilan Proses:'), true);
  assert.equal(xml.includes('Memproses, Menganalisis Data dan Informasi'), true);

  assert.equal(xml.includes('$'), false);
  assert.equal(xml.includes('f(x) = ax + b'), true);
  assert.equal(xml.includes('f(x) = 2x + 5'), true);

  assert.equal(xml.includes('Gambarkan grafik fungsi tersebut.'), true);
  assert.equal(xml.includes('Hitung nilai y = 3x - 1 saat x = 4.'), true);
  assert.equal(xml.includes('Jelaskan arti gradien pada grafik.'), true);
});

test('DocxBuilder enforces Times New Roman 11pt/14pt, Single 1.0 (0 before/after), and dynamic 5-color theme', async () => {
  const header = makeSampleHeader();
  const m1 = makeSampleMeeting(1, 1);

  const redBuf = await Packer.toBuffer(
    buildFullChapterRppmDocument(header, [m1], 'red'),
  );
  const redXml = extractDocxDocumentXml(redBuf);

  assert.equal(redXml.includes('Times New Roman'), true);
  assert.equal(redXml.includes('Calibri'), false);
  assert.equal(redXml.includes('Arial'), false);

  const sizes = [...redXml.matchAll(/w:sz w:val="(\d+)"/g)].map((m) => m[1]);
  assert.ok(sizes.length > 10, 'Expected explicit font size tags in RPPM XML');
  for (const sz of sizes) {
    assert.ok(
      sz === '22' || sz === '28',
      `Unexpected font size w:sz=${sz} in RPPM DOCX (only 22 and 28 allowed)`,
    );
  }
  assert.ok(sizes.includes('28'), 'RPPM title should use 14pt (28)');
  assert.ok(sizes.includes('22'), 'RPPM body should use 11pt (22)');

  const spacings = [...redXml.matchAll(/<w:spacing\b([^/>]*)\/>/g)].map((m) => m[1]);
  assert.ok(spacings.length > 10, 'Expected explicit w:spacing tags in RPPM XML');
  for (const attrs of spacings) {
    assert.ok(
      attrs.includes('w:before="0"') &&
        attrs.includes('w:after="0"') &&
        attrs.includes('w:line="240"'),
      `Non-uniform spacing found in RPPM DOCX: <w:spacing${attrs}/>`,
    );
  }

  assert.equal(redXml.includes('991B1B'), true);
  assert.equal(redXml.includes('FEF2F2'), true);
  assert.equal(redXml.includes('FCA5A5'), true);
  assert.equal(redXml.includes('1E3A8A'), false);

  const lkmOrangeBuf = await Packer.toBuffer(
    buildLkmOnlyDocument(header, [m1], 'dark_orange'),
  );
  const lkmOrangeXml = extractDocxDocumentXml(lkmOrangeBuf);
  assert.equal(lkmOrangeXml.includes('C2410C'), true);
  assert.equal(lkmOrangeXml.includes('FFF7ED'), true);
  assert.equal(lkmOrangeXml.includes('1E3A8A'), false);
});



