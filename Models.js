/**
 * MODEL: Master Data Cabang Lomba (Cascading Dropdown Helper)
 * Mengambil struktur data: Jenis_Lomba -> Kategori -> List Cabang Lomba
 */
function getMasterCabangLomba() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Cabang_Lomba');
  if (!sheet) return {};

  const data = sheet.getDataRange().getValues();
  let structure = {};

  // Header: A:Kode_Cabang, B:Nama_Cabang, C:Kategori, D:Jenis_Lomba
  for (let i = 1; i < data.length; i++) {
    const kode = String(data[i][0] || '').trim();
    const nama = String(data[i][1] || '').trim();
    const kategori = String(data[i][2] || '').trim();
    const jenis = String(data[i][3] || '').trim(); // Perorangan / Beregu

    if (!kode || !jenis || !kategori) continue;

    if (!structure[jenis]) structure[jenis] = {};
    if (!structure[jenis][kategori]) structure[jenis][kategori] = [];

    // Kuota regu berdasarkan Juknis POSPQ (Beregu = 5 orang)
    const maxPeserta = (jenis.toLowerCase() === 'beregu') ? 5 : 1;

    structure[jenis][kategori].push({
      kode: kode,
      nama: nama,
      maxPeserta: maxPeserta
    });
  }
  return structure;
}

/**
 * MODEL: Peserta & Validasi Usia (Mendukung Perorangan & Beregu 1 Nomor Peserta)
 */
function modelAddPeserta(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Peserta');
  const today = new Date();

  let anggotaList = Array.isArray(data.anggota) && data.anggota.length > 0 ? data.anggota : [];
  if (anggotaList.length === 0) {
    anggotaList.push({
      namaPeserta: data.namaPeserta || '',
      jenisKelamin: data.jenisKelamin || '',
      tanggalLahir: data.tanggalLahir || '',
      fotoData: data.fotoData || null,
      aktaData: data.aktaData || null
    });
  }

  const jenisLomba = data.jenisLomba || (anggotaList.length > 1 ? 'Beregu' : 'Perorangan');
  const kategori = data.kategori || 'PAUDQu/TKQ';

  let maxAge = 0;
  let ageDetails = [];
  let isAgeExceeded = false;
  let urlFotoList = [];
  let urlAktaList = [];

  anggotaList.forEach((ang, idx) => {
    let age = 0;
    if (ang.tanggalLahir) {
      const birthDate = new Date(ang.tanggalLahir);
      age = today.getFullYear() - birthDate.getFullYear();
      const m = today.getMonth() - birthDate.getMonth();
      if (m < 0 || (m === 0 && today.getDate() < birthDate.getDate())) {
        age--;
      }
    }
    if (age > maxAge) maxAge = age;
    ageDetails.push(age);

    if (kategori === 'PAUDQu/TKQ' && age > 7) isAgeExceeded = true;
    else if (kategori === 'TPQ' && age > 12) isAgeExceeded = true;

    // Simpan berkas per santri ke Google Drive
    const fotoUrl = ang.fotoData ? saveFileToDrive(ang.fotoData, 'POSPQ_Foto_Santri') : (ang.urlFoto || '');
    const aktaUrl = ang.aktaData ? saveFileToDrive(ang.aktaData, 'POSPQ_Akta_Santri') : (ang.urlAkta || '');

    if (fotoUrl) urlFotoList.push(`[Santri ${idx + 1}] ${fotoUrl}`);
    if (aktaUrl) urlAktaList.push(`[Santri ${idx + 1}] ${aktaUrl}`);
  });

  let statusVerifikasi = isAgeExceeded ? 'DITOLAK USIA TIDAK MEMENUHI' : 'TERVERIFIKASI';

  let namaPesertaDisplay = '';
  let jkDisplay = '';
  let tglLahirDisplay = '';

  if (jenisLomba === 'Beregu' || anggotaList.length > 1) {
    const listMemberStr = anggotaList.map((a, i) => `${i + 1}. ${a.namaPeserta} (${a.jenisKelamin}, ${ageDetails[i]} thn)`).join('; ');
    namaPesertaDisplay = `[REGU] ${listMemberStr}`;
    jkDisplay = 'Beregu/Campuran';
    tglLahirDisplay = anggotaList.map(a => a.tanggalLahir).join(', ');
  } else {
    const p = anggotaList[0];
    namaPesertaDisplay = p.namaPeserta;
    jkDisplay = p.jenisKelamin;
    tglLahirDisplay = p.tanggalLahir;
  }

  const idPeserta = 'PST-' + Date.now();
  const count = sheet.getLastRow();
  const noPeserta = `${kategori === 'PAUDQu/TKQ' ? 'TKQ' : 'TPQ'}-${String(count).padStart(4, '0')}`;

  const row = [
    idPeserta,
    noPeserta,
    data.kabupatenKota,
    namaPesertaDisplay,
    jkDisplay,
    tglLahirDisplay,
    maxAge,
    data.namaLPQ,
    data.noIzinOperasional,
    data.cabangLomba || data.kodeCabang,
    kategori,
    urlFotoList.join(' | '),
    urlAktaList.join(' | '),
    statusVerifikasi,
    new Date()
  ];

  sheet.appendRow(row);
  if (typeof logActivity === 'function') {
    logActivity('SYSTEM', 'REGISTRASI', `Peserta/Regu ${namaPesertaDisplay} terdaftar (${statusVerifikasi})`);
  }

  return {
    success: true,
    status: statusVerifikasi,
    noPeserta: noPeserta,
    age: maxAge,
    jenisLomba: jenisLomba
  };
}

/**
 * MODEL: Pengaturan Nomor Tampil & Acak Sesuai Daerah
 */
function modelGenerateNomorTampil(kodeCabang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPeserta = ss.getSheetByName('Peserta');
  const sheetNomor = ss.getSheetByName('Nomor_Tampil');
  
  const dataPeserta = sheetPeserta.getDataRange().getValues();
  let filtered = [];

  // Filter peserta lolos verifikasi sesuai cabang
  for (let i = 1; i < dataPeserta.length; i++) {
    if (dataPeserta[i][9] === kodeCabang && dataPeserta[i][13] === 'TERVERIFIKASI') {
      filtered.push({
        noPeserta: dataPeserta[i][1],
        kabupaten: dataPeserta[i][2],
        nama: dataPeserta[i][3]
      });
    }
  }

  // Shuffle (Acak urutan)
  filtered.sort(() => Math.random() - 0.5);

  // Simpan Nomor Tampil
  const prefix = kodeCabang;
  filtered.forEach((p, idx) => {
    const nomorTampil = `${prefix}-${String(idx + 1).padStart(3, '0')}`;
    const qrUrl = `https://api.qrserver.com/v1/create-qr-code/?size=150x150&data=${nomorTampil}`;
    sheetNomor.appendRow([
      'NT-' + Date.now() + idx,
      p.noPeserta,
      kodeCabang,
      nomorTampil,
      idx + 1,
      qrUrl
    ]);
  });

  logActivity('ADMIN', 'GENERATE_NOMOR', `Generate Nomor Tampil Cabang ${kodeCabang}`);
  return { success: true, count: filtered.length };
}

/**
 * MODEL: Penilaian Juri & Tie-Breaker Logic
 */
function modelInputNilai(dataNilai) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNilai = ss.getSheetByName('Penilaian');
  
  const totalNilai = (
    Number(dataNilai.n1 || 0) + 
    Number(dataNilai.n2 || 0) + 
    Number(dataNilai.n3 || 0) + 
    Number(dataNilai.n4 || 0) + 
    Number(dataNilai.n5 || 0) + 
    Number(dataNilai.n6 || 0)
  );

  const row = [
    'NIL-' + Date.now(),
    dataNilai.nomorTampil,
    dataNilai.kodeCabang,
    dataNilai.idJuri,
    dataNilai.n1 || 0,
    dataNilai.n2 || 0,
    dataNilai.n3 || 0,
    dataNilai.n4 || 0,
    dataNilai.n5 || 0,
    dataNilai.n6 || 0,
    totalNilai,
    dataNilai.catatan || ''
  ];

  sheetNilai.appendRow(row);
  
  // Trigger Hitung Rekap Nilai Cabang Otomatis
  recalculateJuaraCabang(dataNilai.kodeCabang);
  return { success: true };
}

/**
 * Rekapitulasi Rata-rata 3 Juri & Tie-Breaker Aspek Utama
 */
function recalculateJuaraCabang(kodeCabang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNilai = ss.getSheetByName('Penilaian');
  const sheetNomor = ss.getSheetByName('Nomor_Tampil');
  const sheetPeserta = ss.getSheetByName('Peserta');
  const sheetJuara = ss.getSheetByName('Juara_Cabang');

  const dataNilai = sheetNilai.getDataRange().getValues();
  const scoreMap = {};

  // Kelompokkan Nilai per Nomor Tampil (Rata-rata dari 3 Juri)
  for (let i = 1; i < dataNilai.length; i++) {
    if (dataNilai[i][2] === kodeCabang) {
      const nt = dataNilai[i][1];
      if (!scoreMap[nt]) {
        scoreMap[nt] = { count: 0, a1: 0, a2: 0, a3: 0, total: 0 };
      }
      scoreMap[nt].count += 1;
      scoreMap[nt].a1 += Number(dataNilai[i][4]);
      scoreMap[nt].a2 += Number(dataNilai[i][5]);
      scoreMap[nt].a3 += Number(dataNilai[i][6]);
      scoreMap[nt].total += Number(dataNilai[i][10]);
    }
  }

  let leaderboard = [];
  for (let nt in scoreMap) {
    let cnt = scoreMap[nt].count || 1;
    leaderboard.push({
      nomorTampil: nt,
      avgTotal: scoreMap[nt].total / cnt,
      avgA1: scoreMap[nt].a1 / cnt,
      avgA2: scoreMap[nt].a2 / cnt,
      avgA3: scoreMap[nt].a3 / cnt
    });
  }

  // TIE-BREAKER LOGIC sesuai Juklak:
  // 1. Total Nilai Rata-rata
  // 2. Nilai Aspek 1 Rata-rata
  // 3. Nilai Aspek 2 Rata-rata
  // 4. Nilai Aspek 3 Rata-rata
  leaderboard.sort((a, b) => {
    if (b.avgTotal !== a.avgTotal) return b.avgTotal - a.avgTotal;
    if (b.avgA1 !== a.avgA1) return b.avgA1 - a.avgA1;
    if (b.avgA2 !== a.avgA2) return b.avgA2 - a.avgA2;
    return b.avgA3 - a.avgA3;
  });

  const juara1 = leaderboard[0] ? leaderboard[0].nomorTampil : '-';
  const juara2 = leaderboard[1] ? leaderboard[1].nomorTampil : '-';
  const juara3 = leaderboard[2] ? leaderboard[2].nomorTampil : '-';

  // Simpan / Update ke Juara_Cabang
  let juaraRows = sheetJuara.getDataRange().getValues();
  let found = false;
  for (let j = 1; j < juaraRows.length; j++) {
    if (juaraRows[j][0] === kodeCabang) {
      sheetJuara.getRange(j + 1, 4, 1, 3).setValues([[juara1, juara2, juara3]]);
      found = true;
      break;
    }
  }

  if (!found) {
    sheetJuara.appendRow([kodeCabang, '', '', juara1, juara2, juara3]);
  }

  // Hitung ulang Juara Umum
  recalculateJuaraUmum();
}

/**
 * MODEL: Calculate Juara Umum Akumulasi Poin Daerah
 */
function recalculateJuaraUmum() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetJuaraCabang = ss.getSheetByName('Juara_Cabang');
  const sheetNomor = ss.getSheetByName('Nomor_Tampil');
  const sheetPeserta = ss.getSheetByName('Peserta');
  const sheetJuaraUmum = ss.getSheetByName('Juara_Umum');

  const mapNomorToDaerah = {};
  const dataNomor = sheetNomor.getDataRange().getValues();
  const dataPeserta = sheetPeserta.getDataRange().getValues();

  // Mapping Nomor Peserta -> Daerah
  const mapPesertaDaerah = {};
  for (let p = 1; p < dataPeserta.length; p++) {
    mapPesertaDaerah[dataPeserta[p][1]] = dataPeserta[p][2]; // NoPeserta -> Kabupaten_Kota
  }

  for (let n = 1; n < dataNomor.length; n++) {
    const noPeserta = dataNomor[n][1];
    const nomorTampil = dataNomor[n][3];
    mapNomorToDaerah[nomorTampil] = mapPesertaDaerah[noPeserta];
  }

  const pointSummary = {}; // { "Kab. Bandung": { utama: 0, lainnya: 0, total: 0 } }

  const dataJuara = sheetJuaraCabang.getDataRange().getValues();
  for (let i = 1; i < dataJuara.length; i++) {
    const kodeCabang = dataJuara[i][0];
    const isUtama = (kodeCabang === 'TKQ-DH' || kodeCabang === 'TPQ-THF');
    
    const p1 = isUtama ? 7 : 5;
    const p2 = isUtama ? 5 : 3;
    const p3 = isUtama ? 3 : 1;

    const j1 = mapNomorToDaerah[dataJuara[i][3]];
    const j2 = mapNomorToDaerah[dataJuara[i][4]];
    const j3 = mapNomorToDaerah[dataJuara[i][5]];

    if (j1) addPoints(pointSummary, j1, isUtama, p1);
    if (j2) addPoints(pointSummary, j2, isUtama, p2);
    if (j3) addPoints(pointSummary, j3, isUtama, p3);
  }

  // Formatting Ranking Juara Umum
  let rankingList = [];
  for (let daerah in pointSummary) {
    rankingList.push({
      daerah: daerah,
      utama: pointSummary[daerah].utama,
      lainnya: pointSummary[daerah].lainnya,
      total: pointSummary[daerah].total
    });
  }

  rankingList.sort((a, b) => b.total - a.total);

  // Clear & Rewrite Juara_Umum
  sheetJuaraUmum.getRange('A2:E').clearContent();
  rankingList.forEach((r, idx) => {
    sheetJuaraUmum.appendRow([idx + 1, r.daerah, r.utama, r.lainnya, r.total]);
  });
}

function addPoints(mapObj, daerah, isUtama, point) {
  if (!mapObj[daerah]) {
    mapObj[daerah] = { utama: 0, lainnya: 0, total: 0 };
  }
  if (isUtama) {
    mapObj[daerah].utama += point;
  } else {
    mapObj[daerah].lainnya += point;
  }
  mapObj[daerah].total += point;
}

function logActivity(user, role, activity) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Log_Aktivitas');
  if (sheet) {
    sheet.appendRow([new Date(), user, role, activity, 'OK']);
  }
}