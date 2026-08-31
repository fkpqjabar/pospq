/**
 * Inisialisasi Database Spreadsheet POSPQ FKPQ Jawa Barat
 * Menyiapkan 14 Sheet utama beserta header dan data seed bawaan.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const schema = {
    'Dashboard': ['Metrics', 'Value', 'Last_Updated'],
    'Master_Daerah': ['ID_Daerah', 'Kabupaten_Kota', 'Ketua_Kontingen', 'No_HP', 'Email', 'Status_Verifikasi'],
    'Master_LPQ': ['ID_LPQ', 'Nama_LPQ', 'Jenjang', 'No_Izin_Operasional', 'Alamat', 'Kabupaten_Kota', 'Kepala_LPQ'],
    'Peserta': [
      'ID_Peserta', 'No_Peserta', 'Kabupaten_Kota', 'Nama_Peserta', 'Jenis_Kelamin', 
      'Tanggal_Lahir', 'Usia_Tahun', 'Nama_LPQ', 'No_Izin_Operasional', 'Cabang_Lomba', 
      'Kategori', 'URL_Foto', 'URL_Akta', 'Status_Verifikasi', 'Created_At'
    ],
    'Cabang_Lomba': ['Kode_Cabang', 'Nama_Cabang', 'Kategori', 'Jenis_Lomba', 'Tipe_Lomba', 'Aspek_1', 'Aspek_2', 'Aspek_3', 'Aspek_4', 'Aspek_5', 'Aspek_6'],
    'Nomor_Tampil': ['ID_Nomor', 'No_Peserta', 'Kode_Cabang', 'Nomor_Tampil', 'Urutan_Acak', 'QR_Code_URL'],
    'Penilaian': ['ID_Nilai', 'Nomor_Tampil', 'Kode_Cabang', 'ID_Juri', 'Nilai_Aspek1', 'Nilai_Aspek2', 'Nilai_Aspek3', 'Nilai_Aspek4', 'Nilai_Aspek5', 'Nilai_Aspek6', 'Total_Nilai', 'Catatan'],
    'Juri': ['ID_Juri', 'Nama_Juri', 'Kode_Cabang', 'Kabupaten_Asal', 'Username', 'Password'],
    'Juara_Cabang': ['Kode_Cabang', 'Nama_Cabang', 'Kategori', 'Juara_1', 'Juara_2', 'Juara_3'],
    'Juara_Kategori': ['Kategori', 'Kabupaten_Kota', 'Total_Poin_Kategori', 'Peringkat'],
    'Juara_Umum': ['Peringkat', 'Kabupaten_Kota', 'Poin_Lomba_Utama', 'Poin_Lomba_Lainnya', 'Total_Poin_Akumulasi'],
    'Pengaturan_Poin': ['Kategori_Lomba', 'Juara_1_Poin', 'Juara_2_Poin', 'Juara_3_Poin'],
    'Log_Aktivitas': ['Timestamp', 'User', 'Role', 'Aktivitas', 'Detail'],
    'Pengguna': ['Username', 'Password', 'Nama', 'Role', 'Daerah', 'Kode_Cabang', 'ID_Juri']
  };

  for (let sheetName in schema) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    sheet.clear();
    sheet.getRange(1, 1, 1, schema[sheetName].length)
         .setValues([schema[sheetName]])
         .setFontWeight('bold')
         .setBackground('#1E40AF')
         .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }

  // Seed Data default Pengaturan Poin sesuai Pasal 11 Juklak POSPQ
  const poinSheet = ss.getSheetByName('Pengaturan_Poin');
  if (poinSheet.getLastRow() === 1) {
    poinSheet.appendRow(['Lomba Utama (Doa Harian & Tahfidz)', 7, 5, 3]);
    poinSheet.appendRow(['Lomba Lainnya', 5, 3, 1]);
  }

  // Seed Data Cabang Lomba & Data User Default
  seedCabangLomba(ss);
  seedPengguna(ss);
  
  Logger.log('Inisialisasi database POSPQ selesai!');
}

function seedCabangLomba(ss) {
  const cabangSheet = ss.getSheetByName('Cabang_Lomba');
  if (cabangSheet.getLastRow() > 1) return;

  const dataCabang = [
    ['TKQ-DH', 'Doa Harian', 'PAUDQu/TKQ', 'Perorangan', 'Lomba Utama', 'Makharijul Huruf (45)', 'Kelancaran (35)', 'Ketepatan Doa (20)', '', '', ''],
    ['TKQ-AI', 'Adzan dan Iqamah', 'PAUDQu/TKQ', 'Perorangan', 'Lomba Lainnya', 'Tajwid & Fashahah (45)', 'Lagu & Suara (35)', 'Adab & Kerapihan (20)', '', '', ''],
    ['TKQ-KC', 'Kolase dari Clay', 'PAUDQu/TKQ', 'Perorangan', 'Lomba Lainnya', 'Kesesuaian Tema (20)', 'Kreativitas (25)', 'Teknik (25)', 'Estetika (20)', 'Finishing (10)', ''],
    ['TKQ-GTI', 'Gerak Tari Islami', 'PAUDQu/TKQ', 'Beregu', 'Lomba Lainnya', 'Teknik Gerak (25)', 'Kekompakan (20)', 'Ekspresi (15)', 'Kreativitas (20)', 'Tema Islami (10)', 'Kostum (10)'],
    ['TKQ-SS', 'Senam Santri', 'PAUDQu/TKQ', 'Beregu', 'Lomba Lainnya', 'Ketepatan Gerakan (30)', 'Kekompakan (25)', 'Ketepatan Irama (20)', 'Semangat (15)', 'Kerapian (10)', ''],
    ['TPQ-THF', 'Tahfidz Juz Amma', 'TPQ', 'Perorangan', 'Lomba Utama', 'Tajwid (40)', 'Tahfidz (40)', 'Fashahah & Adab (20)', '', '', ''],
    ['TPQ-TK', 'Tahsinul Kitabah', 'TPQ', 'Perorangan', 'Lomba Lainnya', 'Kaidah Tulisan (50)', 'Keindahan (30)', 'Warna & Ornament (20)', '', '', ''],
    ['TPQ-CAI', 'Ceramah Agama Islam', 'TPQ', 'Perorangan', 'Lomba Lainnya', 'Isi & Bahasa (40)', 'Dalil (25)', 'Retorika (35)', '', '', ''],
    ['TPQ-SPR', 'Lari Sprint', 'TPQ', 'Perorangan', 'Lomba Lainnya', 'Waktu Tempuh (Detik)', '', '', '', '', ''],
    ['TPQ-PTA', 'Puitisasi Terjemah Al-Qur\'an', 'TPQ', 'Beregu', 'Lomba Lainnya', 'Teknik Vokal (40)', 'Penghayatan (30)', 'Gestur (10)', 'Sikap (10)', 'Pakaian (10)', ''],
    ['TPQ-PSB', 'Peragaan Sholat Berjamaah', 'TPQ', 'Beregu', 'Lomba Lainnya', 'Qouliyah (40)', 'Fi\'liyah (40)', 'Pakaian & Adab (20)', '', '', '']
  ];

  cabangSheet.getRange(2, 1, dataCabang.length, dataCabang[0].length).setValues(dataCabang);
}

function seedPengguna(ss) {
  const userSheet = ss.getSheetByName('Pengguna');
  if (userSheet.getLastRow() > 1) return;

  const defaultUsers = [
    ['admin.prov', 'prov123', 'Administrator Provinsi', 'Admin Provinsi', 'ALL', 'ALL', 'ALL'],
    ['admin.bandung', 'kab123', 'Admin Kab. Bandung', 'Admin Kabupaten/Kota', 'Kab. Bandung', 'ALL', 'ALL'],
    ['juri.dh1', 'juri123', 'Juri Doa Harian - 1', 'Dewan Hakim', 'ALL', 'TKQ-DH', 'JURI-1'],
    ['juri.thf1', 'juri123', 'Juri Tahfidz - 1', 'Dewan Hakim', 'ALL', 'TPQ-THF', 'JURI-1']
  ];

  userSheet.getRange(2, 1, defaultUsers.length, defaultUsers[0].length).setValues(defaultUsers);
}