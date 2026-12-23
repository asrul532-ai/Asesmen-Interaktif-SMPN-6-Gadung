/**
 * ============================================================================
 * GOOGLE APPS SCRIPT (Code.gs) - BACKEND "TARIK TAMBANG KUIS"
 * ============================================================================
 * Fitur Utama:
 * 1. Menyajikan aplikasi web HTML ('Index.html') melalui fungsi doGet().
 * 2. Berkomunikasi langsung dengan frontend melalui `google.script.run`
 *    (tanpa memerlukan ContentService atau doPost API eksternal).
 * 3. Otomatis membuat 2 tab sheet di Google Spreadsheet:
 *    - "Bank_Soal"   : Menyimpan paket soal, pertanyaan, opsi A-D, dan kunci.
 *    - "Hasil_Kuis"  : Mencatat riwayat pertandingan, skor benar, waktu, & pemenang.
 * ============================================================================
 */

// Nama sheet yang digunakan di dalam Google Spreadsheet
const SHEET_BANK_SOAL = 'Bank_Soal';
const SHEET_HASIL_KUIS = 'Hasil_Kuis';
const SHEET_SOAL_AKTIF = 'Soal_Aktif';

/**
 * Fungsi setupDatabase wajib untuk menginisialisasi database Spreadsheet beserta sheet dan header.
 * Aman dijalankan berkali-kali tanpa duplikasi data atau sheet.
 */
function setupDatabase() {
  const ss = getOrInitSpreadsheet();
  return { ok: true, status: 'success', spreadsheetId: ss.getId(), name: ss.getName() };
}
function getOrInitSpreadsheet() {
  let ss;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }

  // Jika skrip dibuat secara standalone (bukan dari menu Ekstensi -> Apps Script di Sheets),
  // buat Spreadsheet baru otomatis dan simpan ID-nya di ScriptProperties.
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const savedId = props.getProperty('SPREADSHEET_ID');
    if (savedId) {
      try {
        ss = SpreadsheetApp.openById(savedId);
      } catch (err) {
        ss = null;
      }
    }
    if (!ss) {
      ss = SpreadsheetApp.create('Database Tarik Tambang Kuis');
      props.setProperty('SPREADSHEET_ID', ss.getId());
    }
  }

  // 1. Inisialisasi Sheet "Bank_Soal"
  let sheetSoal = ss.getSheetByName(SHEET_BANK_SOAL);
  if (!sheetSoal) {
    sheetSoal = ss.insertSheet(SHEET_BANK_SOAL);
    const headersSoal = [
      'ID_Paket',
      'Nama_Paket',
      'Deskripsi_Paket',
      'Warna_Tema',
      'Pertanyaan',
      'Pilihan_A',
      'Pilihan_B',
      'Pilihan_C',
      'Pilihan_D',
      'Kunci_Jawaban (A/B/C/D)'
    ];
    sheetSoal.getRange(1, 1, 1, headersSoal.length).setValues(csSheetText_([headersSoal]));
    sheetSoal.getRange(1, 1, 1, headersSoal.length)
      .setFontWeight('bold')
      .setBackground('#1e3a8a')
      .setFontColor('#ffffff');
    sheetSoal.setFrozenRows(1);

    // Isi contoh bank soal bawaan agar tersimpan di Google Sheets
    const defaultBanksSetup = [
      {
        id: 'math_basic',
        title: 'Matematika Dasar & Hitung Cepat',
        desc: 'Operasi hitung campuran, perkalian, pembagian, dan pecahan dasar.',
        color: 'blue',
        items: [
          { question: 'Berapakah hasil dari 15 × 6?', options: ['90', '80', '75', '95'], answerIndex: 0 },
          { question: 'Hasil dari 144 ÷ 12 adalah...', options: ['12', '14', '11', '16'], answerIndex: 0 },
          { question: 'Berapakah hasil dari 45 + 38 - 13?', options: ['70', '60', '75', '80'], answerIndex: 0 },
          { question: 'Bangun datar yang memiliki 3 sisi sama panjang disebut...', options: ['Segitiga Sama Sisi', 'Segitiga Siku-siku', 'Persegi', 'Trapesium'], answerIndex: 0 },
          { question: 'Berapakah 25% dari 200?', options: ['50', '25', '75', '40'], answerIndex: 0 },
          { question: 'Hasil dari 9² (9 kuadrat) adalah...', options: ['81', '18', '72', '99'], answerIndex: 0 },
          { question: 'Sebuah persegi memiliki sisi 7 cm. Berapa kelilingnya?', options: ['28 cm', '49 cm', '14 cm', '21 cm'], answerIndex: 0 },
          { question: 'Berapakah hasil dari 1.000 - 375?', options: ['625', '635', '725', '525'], answerIndex: 0 },
          { question: 'Bilangan prima terkecil adalah...', options: ['2', '1', '3', '5'], answerIndex: 0 },
          { question: '3 jam sama dengan berapa menit?', options: ['180 menit', '120 menit', '150 menit', '240 menit'], answerIndex: 0 },
          { question: 'Hasil dari 18 × 4 adalah...', options: ['72', '64', '76', '68'], answerIndex: 0 },
          { question: 'Jika 3x = 27, maka nilai x adalah...', options: ['9', '7', '8', '6'], answerIndex: 0 }
        ]
      },
      {
        id: 'science_ipa',
        title: 'Ilmu Pengetahuan Alam (IPA)',
        desc: 'Tata surya, makhluk hidup, energi, dan perubahan wujud benda.',
        color: 'emerald',
        items: [
          { question: 'Planet terbesar dalam tata surya kita adalah...', options: ['Jupiter', 'Saturnus', 'Bumi', 'Neptunus'], answerIndex: 0 },
          { question: 'Proses tumbuhan membuat makanan sendiri dengan bantuan cahaya matahari disebut...', options: ['Fotosintesis', 'Respirasi', 'Adaptasi', 'Metamorfosis'], answerIndex: 0 },
          { question: 'Perubahan wujud benda dari cair menjadi gas disebut...', options: ['Menguap', 'Membeku', 'Mencair', 'Menyublim'], answerIndex: 0 },
          { question: 'Bagian tumbuhan yang berfungsi menyerap air dan mineral dari tanah adalah...', options: ['Akar', 'Batang', 'Daun', 'Bunga'], answerIndex: 0 },
          { question: 'Hewan pemakan tumbuhan disebut...', options: ['Herbivora', 'Karnivora', 'Omnivora', 'Insektivora'], answerIndex: 0 },
          { question: 'Sumber energi panas terbesar bagi kehidupan di Bumi adalah...', options: ['Matahari', 'Bulan', 'Listrik', 'Batu Bara'], answerIndex: 0 },
          { question: 'Alat pernapasan pada ikan adalah...', options: ['Insang', 'Paru-paru', 'Trakea', 'Kulit'], answerIndex: 0 },
          { question: 'Gaya yang menyebabkan buah jatuh ke tanah disebut gaya...', options: ['Gravitasi', 'Magnet', 'Gesek', 'Pegas'], answerIndex: 0 },
          { question: 'Benda yang dapat ditarik kuat oleh magnet terbuat dari...', options: ['Besi dan Baja', 'Kayu dan Kertas', 'Plastik dan Kaca', 'Karet dan Kain'], answerIndex: 0 },
          { question: 'Organ tubuh manusia yang berfungsi memompa darah adalah...', options: ['Jantung', 'Paru-paru', 'Hati', 'Ginjal'], answerIndex: 0 },
          { question: 'Planet yang dijuluki sebagai Planet Merah adalah...', options: ['Mars', 'Venus', 'Merkurius', 'Uranus'], answerIndex: 0 },
          { question: 'Bunyi tidak dapat merambat melalui ruang...', options: ['Hampa udara', 'Zat padat', 'Zat cair', 'Udara terbuka'], answerIndex: 0 }
        ]
      },
      {
        id: 'general_ips',
        title: 'Pengetahuan Umum & IPS',
        desc: 'Wawasan nusantara, geografi Indonesia, sejarah, dan budaya.',
        color: 'amber',
        items: [
          { question: 'Semboyan negara Indonesia adalah...', options: ['Bhinneka Tunggal Ika', 'Tut Wuri Handayani', 'Ing Ngarsa Sung Tuladha', 'Garuda Pancasila'], answerIndex: 0 },
          { question: 'Danau vulkanik terbesar di Indonesia dan Asia Tenggara adalah...', options: ['Danau Toba', 'Danau Singkarak', 'Danau Poso', 'Danau Towuti'], answerIndex: 0 },
          { question: 'Hari Kemerdekaan Republik Indonesia diperingati setiap tanggal...', options: ['17 Agustus', '28 Oktober', '10 November', '1 Juni'], answerIndex: 0 },
          { question: 'Lagu kebangsaan Indonesia Raya diciptakan oleh...', options: ['W.R. Supratman', 'Ismail Marzuki', 'C. Simanjuntak', 'Ibu Sud'], answerIndex: 0 },
          { question: 'Pulau terbesar di Indonesia adalah...', options: ['Pulau Kalimantan', 'Pulau Jawa', 'Pulau Sulawesi', 'Pulau Bali'], answerIndex: 0 },
          { question: 'Benua terluas di dunia adalah...', options: ['Benua Asia', 'Benua Afrika', 'Benua Amerika', 'Benua Eropa'], answerIndex: 0 },
          { question: 'Alat musik tradisional Angklung berasal dari provinsi...', options: ['Jawa Barat', 'Jawa Tengah', 'Bali', 'Sumatera Barat'], answerIndex: 0 },
          { question: 'Garis khayal yang membelah Bumi menjadi belahan utara dan selatan adalah...', options: ['Garis Khatulistiwa', 'Garis Bujur', 'Garis Lintang', 'Garis Wallace'], answerIndex: 0 },
          { question: 'Bapak Pendidikan Nasional Indonesia adalah...', options: ['Ki Hajar Dewantara', 'Mohammad Hatta', 'Soekarno', 'Jenderal Sudirman'], answerIndex: 0 },
          { question: 'Mata uang resmi negara Jepang adalah...', options: ['Yen', 'Won', 'Yuan', 'Baht'], answerIndex: 0 },
          { question: 'Candi Buddha terbesar di dunia yang terletak di Magelang adalah...', options: ['Candi Borobudur', 'Candi Prambanan', 'Candi Mendut', 'Candi Sewu'], answerIndex: 0 },
          { question: 'Samudra terluas di permukaan Bumi adalah...', options: ['Samudra Pasifik', 'Samudra Hindia', 'Samudra Atlantik', 'Samudra Arktik'], answerIndex: 0 }
        ]
      },
      {
        id: 'english_basic',
        title: 'Bahasa Inggris Dasar (English)',
        desc: 'Kosakata sehari-hari, tata bahasa dasar (grammar), dan terjemahan.',
        color: 'rose',
        items: [
          { question: 'Apa arti dari kata "Environment" dalam Bahasa Indonesia?', options: ['Lingkungan', 'Pemerintah', 'Pembangunan', 'Pendidikan'], answerIndex: 0 },
          { question: 'She ___ to school every morning by bicycle.', options: ['goes', 'go', 'going', 'gone'], answerIndex: 0 },
          { question: 'Sinonim (persamaan kata) dari "Huge" adalah...', options: ['Enormous', 'Tiny', 'Narrow', 'Weak'], answerIndex: 0 },
          { question: 'Bahasa Inggris dari "Perpustakaan" adalah...', options: ['Library', 'Laboratory', 'Bookstore', 'Canteen'], answerIndex: 0 },
          { question: 'They ___ playing football in the yard yesterday.', options: ['were', 'was', 'are', 'is'], answerIndex: 0 },
          { question: 'Lawan kata (antonym) dari "Expensive" adalah...', options: ['Cheap', 'Rich', 'Heavy', 'Bright'], answerIndex: 0 },
          { question: 'How many days are there in a leap year (tahun kabisat)?', options: ['366 days', '365 days', '364 days', '360 days'], answerIndex: 0 },
          { question: 'What is the past tense (Verb 2) of "Write"?', options: ['Wrote', 'Written', 'Writing', 'Writes'], answerIndex: 0 },
          { question: 'My mother is a doctor. She works in a...', options: ['Hospital', 'Post Office', 'Police Station', 'Harbor'], answerIndex: 0 },
          { question: 'Terjemahan dari "Knowledge is power" adalah...', options: ['Pengetahuan adalah kekuatan', 'Waktu adalah uang', 'Kebersihan pangkal kesehatan', 'Belajar sepanjang hayat'], answerIndex: 0 },
          { question: 'Which one is a fruit?', options: ['Pineapple', 'Carrot', 'Spinach', 'Cabbage'], answerIndex: 0 },
          { question: 'I have ___ apple and two bananas in my bag.', options: ['an', 'a', 'the', 'some'], answerIndex: 0 }
        ]
      }
    ];

    const indexToLetter = ['A', 'B', 'C', 'D'];
    const rowsToAdd = [];
    defaultBanksSetup.forEach(b => {
      b.items.forEach(item => {
        const keyLetter = indexToLetter[item.answerIndex] || 'A';
        rowsToAdd.push([
          b.id,
          b.title,
          b.desc,
          b.color,
          item.question,
          item.options[0],
          item.options[1],
          item.options[2],
          item.options[3],
          keyLetter
        ]);
      });
    });

    if (rowsToAdd.length > 0) {
      sheetSoal.getRange(2, 1, rowsToAdd.length, 10).setValues(csSheetText_(rowsToAdd));
    }
  }

  // 2. Inisialisasi Sheet "Soal_Aktif" (Penyimpanan Soal Berjalan di Server)
  let sheetAktif = ss.getSheetByName(SHEET_SOAL_AKTIF);
  if (!sheetAktif) {
    sheetAktif = ss.insertSheet(SHEET_SOAL_AKTIF);
    const headersAktif = [
      'Pertanyaan',
      'Pilihan_A',
      'Pilihan_B',
      'Pilihan_C',
      'Pilihan_D',
      'Kunci_Jawaban',
      'Nama_Paket'
    ];
    sheetAktif.getRange(1, 1, 1, headersAktif.length).setValues(csSheetText_([headersAktif]));
    sheetAktif.getRange(1, 1, 1, headersAktif.length)
      .setFontWeight('bold')
      .setBackground('#059669')
      .setFontColor('#ffffff');
    sheetAktif.setFrozenRows(1);

    const defaultActiveRows = [
      ['Berapakah hasil dari 15 × 6?', '90', '80', '75', '95', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Hasil dari 144 ÷ 12 adalah...', '12', '14', '11', '16', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Berapakah hasil dari 45 + 38 - 13?', '70', '60', '75', '80', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Bangun datar yang memiliki 3 sisi sama panjang disebut...', 'Segitiga Sama Sisi', 'Segitiga Siku-siku', 'Persegi', 'Trapesium', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Berapakah 25% dari 200?', '50', '25', '75', '40', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Hasil dari 9² (9 kuadrat) adalah...', '81', '18', '72', '99', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Sebuah persegi memiliki sisi 7 cm. Berapa kelilingnya?', '28 cm', '49 cm', '14 cm', '21 cm', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Berapakah hasil dari 1.000 - 375?', '625', '635', '725', '525', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Bilangan prima terkecil adalah...', '2', '1', '3', '5', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['3 jam sama dengan berapa menit?', '180 menit', '120 menit', '150 menit', '240 menit', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Hasil dari 18 × 4 adalah...', '72', '64', '76', '68', 'A', 'Matematika Dasar & Hitung Cepat'],
      ['Jika 3x = 27, maka nilai x adalah...', '9', '7', '8', '6', 'A', 'Matematika Dasar & Hitung Cepat']
    ];
    sheetAktif.getRange(2, 1, defaultActiveRows.length, 7).setValues(csSheetText_(defaultActiveRows));
  }

  // 2. Inisialisasi Sheet "Hasil_Kuis"
  let sheetHasil = ss.getSheetByName(SHEET_HASIL_KUIS);
  if (!sheetHasil) {
    sheetHasil = ss.insertSheet(SHEET_HASIL_KUIS);
    const headersHasil = [
      'Waktu_Selesai',
      'Nama_Paket_Soal',
      'Total_Soal',
      'Skor_Benar_Biru',
      'Waktu_Biru_Detik',
      'Skor_Benar_Merah',
      'Waktu_Merah_Detik',
      'Tim_Pemenang',
      'Keterangan',
      'Skor_Benar_Hijau',
      'Waktu_Hijau_Detik',
      'Skor_Benar_Kuning',
      'Waktu_Kuning_Detik'
    ];
    sheetHasil.getRange(1, 1, 1, headersHasil.length).setValues(csSheetText_([headersHasil]));
    sheetHasil.getRange(1, 1, 1, headersHasil.length)
      .setFontWeight('bold')
      .setBackground('#dc2626')
      .setFontColor('#ffffff');
    sheetHasil.setFrozenRows(1);
  } else {
    // Tambahkan kolom Tim Hijau dan Kuning di akhir jika sheet lama masih 9 kolom
    if (sheetHasil.getLastColumn() === 9) {
      const extraHeaders = [
        'Skor_Benar_Hijau',
        'Waktu_Hijau_Detik',
        'Skor_Benar_Kuning',
        'Waktu_Kuning_Detik'
      ];
      sheetHasil.getRange(1, 10, 1, extraHeaders.length).setValues(csSheetText_([extraHeaders]));
      sheetHasil.getRange(1, 10, 1, extraHeaders.length)
        .setFontWeight('bold')
        .setBackground('#dc2626')
        .setFontColor('#ffffff');
    }
  }

  return ss;
}

/**
 * ============================================================================
 * ENTRYPOINT WEB APP (doGet)
 * ============================================================================
 * Menyajikan file HTML bernama "Index.html" di proyek Apps Script.
 * Semua pertukaran data antara HTML dan Google Sheets dilakukan langsung
 * melalui `google.script.run` pada sisi klien.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Tarik Tambang Kuis - Pembelajaran Interaktif')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

/**
 * Memastikan database siap dan terinisialisasi saat web app dimuat.
 */
function csAppUrl() {
  return ScriptApp.getService().getUrl();
}

/**
 * ============================================================================
 * FUNGSI LOGIKA DATA (DIPANGGIL LANGSUNG DARI HTML VIA google.script.run)
 * ============================================================================
 */

/**
 * Mengambil dan mengelompokkan seluruh soal dari sheet "Bank_Soal"
 * menjadi format array paket soal yang siap dibaca oleh aplikasi frontend.
 */
function getAllQuestionBanks() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedData = cache.get('QUESTION_BANKS_CACHE_V2');
    if (cachedData) {
      return JSON.parse(cachedData);
    }

    const ss = getOrInitSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_BANK_SOAL);
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      const resEmpty = { status: 'success', banks: [] };
      return resEmpty;
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    const bankMap = {};
    const bankOrder = [];

    const letterToIndex = { 'A': 0, 'B': 1, 'C': 2, 'D': 3 };

    for (let i = 0, len = data.length; i < len; i++) {
      const row = data[i];
      const idPaket = String(row[0] || '').trim();
      const namaPaket = String(row[1] || '').trim();
      const descPaket = String(row[2] || '').trim();
      const warna = String(row[3] || 'blue').trim().toLowerCase();
      const pertanyaan = String(row[4] || '').trim();
      const optA = String(row[5] || '').trim();
      const optB = String(row[6] || '').trim();
      const optC = String(row[7] || '').trim();
      const optD = String(row[8] || '').trim();
      const kunciHuruf = String(row[9] || 'A').trim().toUpperCase();

      if (!idPaket || !pertanyaan || !optA || !optB || !optC || !optD) {
        continue;
      }

      if (!bankMap[idPaket]) {
        bankMap[idPaket] = {
          id: idPaket,
          title: namaPaket || 'Paket Soal Tanpa Nama',
          desc: descPaket || 'Paket soal dari Google Sheets',
          color: ['blue', 'emerald', 'amber', 'rose'].includes(warna) ? warna : 'blue',
          items: []
        };
        bankOrder.push(idPaket);
      }

      const answerIdx = letterToIndex.hasOwnProperty(kunciHuruf) ? letterToIndex[kunciHuruf] : 0;

      bankMap[idPaket].items.push({
        question: pertanyaan,
        options: [optA, optB, optC, optD],
        answerIndex: answerIdx
      });
    }

    const banks = bankOrder.map((id) => {
      const b = bankMap[id];
      b.badge = b.items.length + ' Soal';
      return b;
    });

    const result = {
      status: 'success',
      spreadsheetUrl: ss.getUrl(),
      banks: banks
    };

    try {
      cache.put('QUESTION_BANKS_CACHE_V2', JSON.stringify(result), 21600);
    } catch (e) {}

    return result;
  } catch (err) {
    return {
      status: 'error',
      message: err.toString(),
      banks: []
    };
  }
}

/**
 * Menyimpan paket bank soal baru (hasil impor massal atau tambah satuan guru) ke sheet "Bank_Soal".
 */
function saveQuestionBank(bankObj) {
  try {
    if (!bankObj || !Array.isArray(bankObj.items) || bankObj.items.length === 0) {
      return { ok: false, status: 'error', message: 'Data paket soal kosong atau tidak valid.' };
    }

    const ss = getOrInitSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_BANK_SOAL);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_BANK_SOAL);
    }
    
    const indexToLetter = ['A', 'B', 'C', 'D'];
    const bankId = String(bankObj.id || ('gs_' + new Date().getTime()));
    const title = String(bankObj.title || 'Paket Soal Baru');
    const desc = String(bankObj.desc || 'Diimpor dari aplikasi Tarik Tambang Kuis');
    const color = String(bankObj.color || 'blue');

    const rowsToInsert = bankObj.items.map((item) => {
      const opts = item.options || ['', '', '', ''];
      const keyLetter = indexToLetter[item.answerIndex] || 'A';
      return [
        bankId,
        title,
        desc,
        color,
        String(item.question || ''),
        String(opts[0] || ''),
        String(opts[1] || ''),
        String(opts[2] || ''),
        String(opts[3] || ''),
        keyLetter
      ];
    });

    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToInsert.length, 10).setValues(csSheetText_(rowsToInsert));

    try {
      CacheService.getScriptCache().remove('QUESTION_BANKS_CACHE_V2');
    } catch (e) {}

    return {
      ok: true,
      status: 'success',
      message: 'Berhasil menyimpan ' + rowsToInsert.length + ' soal ke Google Sheets.',
      bankId: bankId
    };
  } catch (err) {
    return { ok: false, status: 'error', message: err.toString() };
  }
}

/**
 * Menghapus semua baris soal milik suatu paket (berdasarkan ID_Paket) di sheet "Bank_Soal".
 */
function deleteQuestionBank(bankId) {
  if (!bankId) {
    return { status: 'error', message: 'ID Paket tidak ditemukan.' };
  }

  const ss = getOrInitSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_BANK_SOAL);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return { status: 'success', deletedRows: 0 };
  }

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let deletedCount = 0;

  // Iterasi dari bawah ke atas agar indeks baris tidak bergeser saat dihapus
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]).trim() === String(bankId).trim()) {
      sheet.deleteRow(i + 2);
      deletedCount++;
    }
  }

  try {
    CacheService.getScriptCache().remove('QUESTION_BANKS_CACHE');
  } catch (e) {}

  return {
    ok: true,
    status: 'success',
    message: 'Paket soal dihapus dari Google Sheets.',
    deletedRows: deletedCount
  };
}

/**
 * Menghapus seluruh isi bank soal di Google Sheets.
 */
function clearAllQuestionBanks() {
  const ss = getOrInitSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_BANK_SOAL);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }

  try {
    CacheService.getScriptCache().remove('QUESTION_BANKS_CACHE_V2');
  } catch (e) {}

  return { ok: true, status: 'success', message: 'Semua soal berhasil dihapus.' };
}

/**
 * Mengambil daftar soal aktif yang sedang digunakan saat kuis berjalan dari sheet "Soal_Aktif".
 */
function getActiveQuestions() {
  try {
    const cache = CacheService.getScriptCache();
    const cachedActive = cache.get('ACTIVE_QUESTIONS_CACHE');
    if (cachedActive) {
      return JSON.parse(cachedActive);
    }

    const ss = getOrInitSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_SOAL_AKTIF);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_SOAL_AKTIF);
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { ok: true, status: 'success', bankTitle: '', questions: [] };
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const questions = [];
    const letterToIdx = { 'A': 0, 'B': 1, 'C': 2, 'D': 3 };
    let bankTitle = '';

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const qText = String(row[0] || '').trim();
      const optA = String(row[1] || '').trim();
      const optB = String(row[2] || '').trim();
      const optC = String(row[3] || '').trim();
      const optD = String(row[4] || '').trim();
      const keyLetter = String(row[5] || 'A').trim().toUpperCase();
      if (row[6] && !bankTitle) {
        bankTitle = String(row[6]).trim();
      }

      if (!qText || !optA) continue;

      questions.push({
        id: 'q_' + (i + 1),
        question: qText,
        options: [optA, optB, optC, optD],
        answerIndex: letterToIdx.hasOwnProperty(keyLetter) ? letterToIdx[keyLetter] : 0
      });
    }

    const resActive = {
      ok: true,
      status: 'success',
      bankTitle: bankTitle,
      questions: questions
    };

    try {
      cache.put('ACTIVE_QUESTIONS_CACHE', JSON.stringify(resActive), 21600);
    } catch (e) {}

    return resActive;
  } catch (err) {
    return {
      ok: false,
      status: 'error',
      error: err.toString(),
      message: err.toString(),
      questions: []
    };
  }
}

/**
 * Menyimpan seluruh daftar soal aktif yang dipilih atau diubah oleh guru langsung ke sheet "Soal_Aktif" di server (dioptimalkan tanpa hapus baris penuh untuk kecepatan kilat).
 */
function saveActiveQuestions(questions, bankTitle) {
  try {
    const ss = getOrInitSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_SOAL_AKTIF);
    if (!sheet) {
      setupDatabase();
      sheet = ss.getSheetByName(SHEET_SOAL_AKTIF);
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 7).clearContent();
    }

    if (!Array.isArray(questions) || questions.length === 0) {
      return { ok: true, status: 'success', count: 0 };
    }

    const indexToLetter = ['A', 'B', 'C', 'D'];
    const rows = questions.map(function(q) {
      const opts = q.options || ['', '', '', ''];
      const keyLetter = indexToLetter[q.answerIndex] || 'A';
      return [
        String(q.question || ''),
        String(opts[0] || ''),
        String(opts[1] || ''),
        String(opts[2] || ''),
        String(opts[3] || ''),
        keyLetter,
        String(bankTitle || '')
      ];
    });

    sheet.getRange(2, 1, rows.length, 7).setValues(csSheetText_(rows));

    try {
      CacheService.getScriptCache().remove('ACTIVE_QUESTIONS_CACHE');
    } catch (e) {}

    return { ok: true, status: 'success', count: rows.length };
  } catch (err) {
    return { ok: false, status: 'error', error: err.toString(), message: err.toString() };
  }
}

/**
 * Menyimpan rekap hasil akhir pertandingan ke sheet "Hasil_Kuis".
 */
function saveMatchResult(resultObj) {
  if (!resultObj) {
    return { status: 'error', message: 'Data hasil pertandingan kosong.' };
  }

  const ss = getOrInitSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_HASIL_KUIS);

  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Makassar', 'yyyy-MM-dd HH:mm:ss');

  sheet.appendRow(csSheetText_([
    timestamp,
    resultObj.packName || 'Soal Kustom',
    resultObj.totalQuestions || 0,
    resultObj.scoreBlue || 0,
    resultObj.timeBlueSec || 0,
    resultObj.scoreRed || 0,
    resultObj.timeRedSec || 0,
    resultObj.winner || '-',
    resultObj.reason || '-',
    resultObj.scoreGreen || 0,
    resultObj.timeGreenSec || 0,
    resultObj.scoreYellow || 0,
    resultObj.timeYellowSec || 0
  ]));

  return {
    status: 'success',
    message: 'Hasil pertandingan berhasil direkam ke Google Sheets.'
  };
}

/**
 * Mengambil rekap riwayat hasil kuis dari sheet "Hasil_Kuis".
 */
function getMatchHistory() {
  try {
    const ss = getOrInitSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_HASIL_KUIS);
    if (!sheet) return { ok: true, history: [] };
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: true, history: [] };
    
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    const history = data.map(row => ({
      timestamp: row[0] ? String(row[0]) : '',
      packName: row[1] ? String(row[1]) : '',
      totalQuestions: row[2] || 0,
      scoreBlue: row[3] || 0,
      timeBlueSec: row[4] || 0,
      scoreRed: row[5] || 0,
      timeRedSec: row[6] || 0,
      winner: row[7] || '-',
      reason: row[8] || '-',
      scoreGreen: row[9] || 0,
      timeGreenSec: row[10] || 0,
      scoreYellow: row[11] || 0,
      timeYellowSec: row[12] || 0
    })).reverse(); // Urutkan terbaru di atas

    return { ok: true, history: history };
  } catch (err) {
    return { ok: false, error: err.toString(), history: [] };
  }
}

/* ===== CodeStudio: backup harian — dibuat otomatis, jangan diubah ===== */
/**
 * Backup harian: setiap malam semua sheet disalin ke spreadsheet "<nama> — Backup",
 * satu salinan per hari (Senin…Minggu), jadi 7 hari terakhir selalu tersimpan.
 * Aktifkan sekali: pilih aktifkanBackupHarian di editor Apps Script, lalu Jalankan.
 */
function csHanyaPemilik_() {
  var me = Session.getActiveUser().getEmail();
  if (!me || me !== Session.getEffectiveUser().getEmail()) {
    throw new Error('Hanya pemilik skrip yang boleh menjalankan backup.');
  }
}

function backupSekarang() {
  csHanyaPemilik_();
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  var source = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!source) throw new Error('Spreadsheet aplikasi belum ada. Jalankan setupDatabase dulu.');
  var backup = null;
  var backupId = props.getProperty('CS_BACKUP_ID');
  if (backupId) {
    try { backup = SpreadsheetApp.openById(backupId); } catch (e) { backup = null; }
  }
  var created = false;
  if (!backup) {
    backup = SpreadsheetApp.create(source.getName() + ' — Backup');
    props.setProperty('CS_BACKUP_ID', backup.getId());
    created = true;
  }
  var blank = created ? backup.getSheets()[0] : null;
  var day = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][new Date().getDay()];
  source.getSheets().forEach(function (sheet) {
    var name = (sheet.getName() + ' · ' + day).slice(0, 99);
    var old = backup.getSheetByName(name);
    var copy = sheet.copyTo(backup);
    if (old) backup.deleteSheet(old);
    copy.setName(name);
  });
  if (blank && backup.getSheets().length > 1) backup.deleteSheet(blank);
  return { ok: true, url: backup.getUrl(), day: day };
}

function aktifkanBackupHarian() {
  csHanyaPemilik_();
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'backupSekarang') ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('backupSekarang').timeBased().everyDays(1).atHour(1).create();
  return backupSekarang();
}
/* ===== /CodeStudio backup ===== */

/* ---- Added by CodeStudio: values kept as the preview kept them -------------
 * Google Sheets turns text such as "2026-01", "10:30", "15/01/2026" or "50.000"
 * into a date, a time or a number when it is written; the preview keeps it as
 * text. Written with an apostrophe it stays exactly the text the app saved.
 */
var csConverts_ = [/^\d{4}[-/.]\d{1,2}$/, /^\d{1,2}[-/.]\d{4}$/, /^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}(?:[ T].*)?$/, /^\d{1,2}[-/.]\d{1,2}(?:[-/.]\d{2,4})?(?:\s.*)?$/, /^\d{1,2}\s+[A-Za-z]+\.?\s+\d{2,4}$/, /^[A-Za-z]+\.?\s+\d{1,2},?\s+\d{4}$/, /^(?:jan|feb|mar|apr|mei|may|jun|jul|agu|ags|aug|sep|okt|oct|nov|des|dec)[a-z]*\.?[\s-]+\d{2,4}$/i, /^\d{1,2}[:.]\d{2}(?:[:.]\d{2})?(?:\s*[AaPp][Mm])?$/, /^[-+]?\d{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?$/, /^[-+]?\d+,\d+$/, /^[-+]?\d+(?:[.,]\d+)?\s*%$/, /^(?:rp\.?|idr|\$|usd|€|£)\s*[-+]?[\d.,]+$/i, /^[-+]?\d+(?:\.\d+)?e[-+]?\d+$/i];
var csSame_ = [/^[-+]?\d+(?:\.\d+)?$/, /^(?:true|false)$/i, /^\d{4}-\d{2}-\d{2}(?: \d{1,2}:\d{2}(?::\d{2})?)?$/];
function csSheetText_(value, depth) {
  if (typeof value === 'string') {
    var t = value.trim();
    if (!t || value.charAt(0) === "'" || value.charAt(0) === '=') return value;
    // "50.000" is fifty thousand to an Indonesian Sheet and 50 to the preview: text in both.
    if (/^[-+]?\d{1,3}(?:\.\d{3})+$/.test(t)) return "'" + value;
    for (var k = 0; k < csSame_.length; k++) if (csSame_[k].test(t)) return value;
    for (var i = 0; i < csConverts_.length; i++) if (csConverts_[i].test(t)) return "'" + value;
    return value;
  }
  if (Array.isArray(value) && (depth || 0) < 2) {
    return value.map(function (item) { return csSheetText_(item, (depth || 0) + 1); });
  }
  return value;
}

/* ---- Added by CodeStudio: replies the page can receive ----------------------
 * google.script.run turns a reply that contains a Date into null, so dates are
 * sent as text ("2026-10-14", or "2026-10-14T09:30:00" with a time). Calls
 * between server functions keep their Dates.
 */
var csZone_ = null;
function csPlain_(value, depth) {
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return '';
    if (!csZone_) csZone_ = Session.getScriptTimeZone();
    return Utilities.formatDate(value, csZone_, "yyyy-MM-dd'T'HH:mm:ss").replace('T00:00:00', '');
  }
  if (!value || typeof value !== 'object' || (depth || 0) > 40) return value;
  var next = (depth || 0) + 1;
  if (Array.isArray(value)) return value.map(function (item) { return csPlain_(item, next); });
  var proto = Object.getPrototypeOf(value);
  if (proto !== Object.prototype && proto !== null) return value;
  var out = {};
  Object.keys(value).forEach(function (key) { out[key] = csPlain_(value[key], next); });
  return out;
}
(function (names) {
  var depth = 0;
  names.forEach(function (name) {
    var original = globalThis[name];
    if (typeof original !== 'function') return;
    globalThis[name] = function () {
      depth++;
      var result;
      try {
        result = original.apply(this, arguments);
      } finally {
        depth--;
      }
      return depth === 0 ? csPlain_(result) : result;
    };
  });
})(["deleteQuestionBank","getActiveQuestions","getAllQuestionBanks","getMatchHistory","saveActiveQuestions","saveMatchResult","saveQuestionBank","setupDatabase"]);
