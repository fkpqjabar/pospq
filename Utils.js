/**
 * Utility & Helper Functions POSPQ
 */

// 1. Hitung Usia Santri Berdasarkan Tanggal Lahir
function hitungUsia(tanggalLahirStr) {
  const birthDate = new Date(tanggalLahirStr);
  const today = new Date();
  
  let age = today.getFullYear() - birthDate.getFullYear();
  const monthDiff = today.getMonth() - birthDate.getMonth();
  
  if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < birthDate.getDate())) {
    age--;
  }
  
  return { tahun: age };
}

// 2. Verifikasi Batas Usia Berdasarkan Kategori Juklak
function verifikasiUsiaLomba(kategori, usiaTahun) {
  if (kategori === 'PAUDQu/TKQ' && usiaTahun > 7) {
    return {
      lolos: false,
      pesan: `Usia santri (${usiaTahun} tahun) melebihi batas maksimal kategori PAUDQu/TKQ (Maksimal 7 tahun).`
    };
  }
  if (kategori === 'TPQ' && usiaTahun > 12) {
    return {
      lolos: false,
      pesan: `Usia santri (${usiaTahun} tahun) melebihi batas maksimal kategori TPQ (Maksimal 12 tahun).`
    };
  }
  return { lolos: true, pesan: 'Usia memenuhi syarat.' };
}

// 3. Generate Nomor Peserta Unik
function generateNoPeserta(kabupatenKota, kodeCabang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Peserta');
  const totalRow = sheet.getLastRow();
  
  const sequence = String(totalRow).padStart(3, '0');
  return `${kodeCabang}-${sequence}`;
}

// 4. Pencatatan Log Aktivitas Sistem
function logActivity(user, aktivitas, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Log_Aktivitas');
    sheet.appendRow([new Date(), user || 'SYSTEM', 'SYSTEM_ROLE', aktivitas, detail]);
  } catch(e) {
    Logger.log('Log Activity Error: ' + e.toString());
  }
}