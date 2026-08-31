/**
 * CONTROLLERS.GS - POSPQ FKPQ JAWA BARAT
 * Layer API Controller yang menghubungkan Frontend (Index.html) dengan Model & Service.
 */

/**
 * Helper: Ambil Sheet berdasarkan Nama atau Fallback Alias
 */
function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    if (name === 'Nilai') sheet = ss.getSheetByName('Penilaian');
    if (name === 'Peserta') sheet = ss.getSheetByName('Peserta');
  }
  return sheet;
}

/**
 * Helper: Format QR Code URL
 */
function apiGetQRCodeURL(id) {
  return `https://quickchart.io/qr?text=${encodeURIComponent(id)}&size=150`;
}

/**
 * Helper: Normalisasi Nama Kabupaten/Kota
 */
function cleanKabNama(str) {
  if (!str) return '';
  return String(str)
    .toLowerCase()
    .replace(/^admin\s+/i, '')
    .replace(/^kab\.\s*/i, '')
    .replace(/^kabupaten\s*/i, '')
    .replace(/^kota\s*/i, '')
    .replace(/[^a-z0-9]/g, '')
    .trim();
}

/**
 * API Controller: Login User Multi-Role
 */
function apiLogin(username, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userSheet = ss.getSheetByName('Pengguna');
  if (!userSheet) return { success: false, message: 'Sheet Pengguna tidak ditemukan!' };

  const data = userSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(username).trim() && String(data[i][1]).trim() === String(password).trim()) {
      const user = {
        username: data[i][0],
        nama: data[i][2],
        role: data[i][3],
        daerah: data[i][4],
        kodeCabang: data[i][5],
        idJuri: data[i][6]
      };
      logActivity(user.username, 'AUTH', `LOGIN_SUCCESS: ${user.role}`);
      return { success: true, user: user };
    }
  }
  return { success: false, message: 'Username atau Password salah!' };
}

/**
 * API Controller: Mengambil Data Summary Dashboard Realtime
 */
function getDashboardSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const totalDaerah = Math.max(0, (ss.getSheetByName('Master_Daerah') ? ss.getSheetByName('Master_Daerah').getLastRow() - 1 : 0));
  const totalPeserta = Math.max(0, (ss.getSheetByName('Peserta') ? ss.getSheetByName('Peserta').getLastRow() - 1 : 0));
  const totalCabang = Math.max(0, (ss.getSheetByName('Cabang_Lomba') ? ss.getSheetByName('Cabang_Lomba').getLastRow() - 1 : 0));
  const totalJuara = Math.max(0, (ss.getSheetByName('Juara_Cabang') ? ss.getSheetByName('Juara_Cabang').getLastRow() - 1 : 0));

  const juaraUmumSheet = ss.getSheetByName('Juara_Umum');
  const juaraUmumData = juaraUmumSheet ? juaraUmumSheet.getRange('A2:E6').getValues() : [];

  return {
    metrics: {
      totalDaerah: totalDaerah,
      totalPeserta: totalPeserta,
      totalCabang: totalCabang,
      totalJuara: totalJuara
    },
    topLeaderboard: juaraUmumData
  };
}

/**
 * API: Hitung Statistik Dashboard Berdasarkan Role User
 */
function apiGetDashboardStats(userParam) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetPeserta = ss.getSheetByName('Peserta');
    const sheetCabang = ss.getSheetByName('Cabang_Lomba') || ss.getSheetByName('Master_Cabang') || ss.getSheetByName('Detail_Cabang');
    const sheetNomor = ss.getSheetByName('Nomor_Tampil');
    const sheetNilai = ss.getSheetByName('Penilaian');

    const role = String((userParam && (userParam.role || userParam.userRole)) || '').toLowerCase();
    
    const rawKabUser = userParam ? (
      userParam.kabKota || 
      userParam.kabupatenKota || 
      userParam.kabupaten || 
      userParam.namaKabKota || 
      userParam.daerah || 
      userParam.nama || 
      ''
    ) : '';
    const cleanUserKab = cleanKabNama(rawKabUser);
    const userKodeCabang = String((userParam && (userParam.kodeCabang || userParam.kode_cabang)) || '').trim().toLowerCase();

    const isAdminProv = role.includes('admin prov') || role.includes('provinsi') || role.includes('superadmin');
    const isJuriOrHakim = role.includes('juri') || role.includes('dewan hakim') || role.includes('hakim');
    const isAdminKab = role.includes('admin kab') || role.includes('kabupaten') || role.includes('kota');

    let countKabKota = 0;
    let countPeserta = 0;
    let countCabang = 0;
    let countJuara = 0;

    if (isAdminProv) {
      if (sheetPeserta) {
        const dataP = sheetPeserta.getDataRange().getValues();
        if (dataP.length > 1) {
          const headers = dataP[0].map(h => String(h).toLowerCase().trim());
          let iKab = headers.findIndex(h => h.includes('kab') || h.includes('kota') || h.includes('daerah'));
          if (iKab === -1) iKab = 2;

          let setKab = new Set();
          for (let i = 1; i < dataP.length; i++) {
            const kab = String(dataP[i][iKab] || '').trim();
            if (kab) setKab.add(cleanKabNama(kab));
          }
          countKabKota = setKab.size;
          countPeserta = dataP.length - 1;
        }
      }

      if (sheetCabang) {
        const dataC = sheetCabang.getDataRange().getValues();
        if (dataC.length > 1) countCabang = dataC.length - 1;
      }

      if (sheetNilai) {
        const resHasil = apiGetHasilNilaiCabang('');
        if (resHasil && resHasil.success && resHasil.data) {
          countJuara = resHasil.data.filter(item => item.peringkat <= 3).length;
        }
      }
    } else if (isJuriOrHakim) {
      if (sheetNomor && userKodeCabang) {
        const dataN = sheetNomor.getDataRange().getValues();
        if (dataN.length > 1) {
          const headers = dataN[0].map(h => String(h).toLowerCase().trim());
          let iKodeC = headers.findIndex(h => h.includes('kode_cabang') || h.includes('kodecabang') || h.includes('cabang'));
          if (iKodeC === -1) iKodeC = 2;

          let count = 0;
          for (let i = 1; i < dataN.length; i++) {
            const kCab = String(dataN[i][iKodeC] || '').trim().toLowerCase();
            if (kCab === userKodeCabang) count++;
          }
          countPeserta = count;
        }
      }
    } else if (isAdminKab) {
      if (sheetPeserta) {
        const dataP = sheetPeserta.getDataRange().getValues();
        if (dataP.length > 1) {
          const headers = dataP[0].map(h => String(h).toLowerCase().trim());
          let iKab = headers.findIndex(h => h.includes('kab') || h.includes('kota') || h.includes('daerah'));
          let iCab = headers.findIndex(h => h.includes('cabang') || h.includes('kode'));

          if (iKab === -1) iKab = 2;
          if (iCab === -1) iCab = 9;

          let setCabangKab = new Set();
          let pCount = 0;

          for (let i = 1; i < dataP.length; i++) {
            const rowKabClean = cleanKabNama(dataP[i][iKab]);
            const rowCabang = String(dataP[i][iCab] || '').trim();

            if (cleanUserKab && (rowKabClean === cleanUserKab || rowKabClean.includes(cleanUserKab) || cleanUserKab.includes(rowKabClean))) {
              pCount++;
              if (rowCabang) setCabangKab.add(rowCabang);
            }
          }

          countPeserta = pCount;
          countCabang = setCabangKab.size;
        }
      }
    }

    return {
      success: true,
      data: {
        kabKota: countKabKota,
        peserta: countPeserta,
        cabang: countCabang,
        juara: countJuara
      }
    };

  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * API Controller: Pendaftaran Peserta Baru
 */
function apiSubmitPeserta(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Peserta');
    
    // Delegasi Validasi Usia ke Utils.gs
    const usiaObj = hitungUsia(data.tanggalLahir);
    const validasiUsia = verifikasiUsiaLomba(data.kategori, usiaObj.tahun);
    
    if (!validasiUsia.lolos) {
      return { success: false, status: 'DISKUALIFIKASI_USIA', message: validasiUsia.pesan };
    }

    // Delegasi Upload ke DriveService.gs
    const folderTarget = `${data.kabupatenKota}/${data.cabangLomba}`;
    const urlFoto = data.fileFotoBase64 ? uploadFileToDrive(data.fileFotoBase64, `FOTO_${data.namaPeserta}`, folderTarget) : '';
    const urlAkta = data.fileAktaBase64 ? uploadFileToDrive(data.fileAktaBase64, `AKTA_${data.namaPeserta}`, folderTarget) : '';

    const idPeserta = 'PST-' + Utilities.getUuid().substring(0, 8).toUpperCase();
    
    // Delegasi ke Utils.gs
    const noPeserta = generateNoPeserta(data.kabupatenKota, data.cabangLomba);
    const createdAt = new Date();

    sheet.appendRow([
      idPeserta, noPeserta, data.kabupatenKota, data.namaPeserta,
      data.jenisKelamin, data.tanggalLahir, usiaObj.tahun, data.namaLPQ,
      data.noIzinOperasional, data.cabangLomba, data.kategori,
      urlFoto, urlAkta, 'TERVERIFIKASI', createdAt
    ]);

    // Delegasi Email ke EmailService.gs
    if (data.emailKontingen) {
      sendBuktiPendaftaranEmail(data.emailKontingen, {
        noPeserta: noPeserta,
        namaPeserta: data.namaPeserta,
        kabupatenKota: data.kabupatenKota,
        namaLPQ: data.namaLPQ,
        cabangLomba: data.cabangLomba,
        statusVerifikasi: 'TERVERIFIKASI'
      });
    }

    // Delegasi Log ke Utils.gs / Models.gs
    logActivity(data.kabupatenKota, 'REGISTRASI', `Pendaftaran Santri: ${data.namaPeserta} (${noPeserta})`);

    return {
      success: true,
      status: 'TERVERIFIKASI',
      noPeserta: noPeserta,
      message: 'Peserta berhasil didaftarkan dan berkas ter-upload!'
    };

  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * API: Ambil Daftar Peserta Berdasarkan Daerah
 */
function apiGetPesertaByDaerah(daerah) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Peserta');
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (daerah === 'ALL' || row[2] === daerah) {
        let tglStr = row[5];
        if (row[5] instanceof Date) {
          tglStr = Utilities.formatDate(row[5], Session.getScriptTimeZone(), 'yyyy-MM-dd');
        }
        result.push({
          idPeserta: row[0],
          noPeserta: row[1],
          kabupatenKota: row[2],
          namaPeserta: row[3],
          jenisKelamin: row[4],
          tanggalLahir: tglStr,
          usiaTahun: row[6],
          namaLPQ: row[7],
          noIzinOperasional: row[8],
          cabangLomba: row[9],
          kategori: row[10],
          urlFoto: row[11],
          urlAkta: row[12],
          statusVerifikasi: row[13]
        });
      }
    }
    return result;
  } catch (e) {
    return [];
  }
}

/**
 * API: Update Data Peserta
 */
function apiUpdatePeserta(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Peserta');
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
      if (values[i][0] === data.idPeserta) {
        const rowNum = i + 1;
        
        const usiaObj = hitungUsia(data.tanggalLahir);
        const validasiUsia = verifikasiUsiaLomba(data.kategori, usiaObj.tahun);
        if (!validasiUsia.lolos) {
          return { success: false, message: validasiUsia.pesan };
        }

        sheet.getRange(rowNum, 4).setValue(data.namaPeserta);
        sheet.getRange(rowNum, 5).setValue(data.jenisKelamin);
        sheet.getRange(rowNum, 6).setValue(data.tanggalLahir);
        sheet.getRange(rowNum, 7).setValue(usiaObj.tahun);
        sheet.getRange(rowNum, 8).setValue(data.namaLPQ);
        sheet.getRange(rowNum, 9).setValue(data.noIzinOperasional);
        sheet.getRange(rowNum, 10).setValue(data.cabangLomba);
        sheet.getRange(rowNum, 11).setValue(data.kategori);

        logActivity(data.kabupatenKota, 'UPDATE_PESERTA', `Update data peserta ID: ${data.idPeserta}`);
        return { success: true, message: 'Data peserta berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Data peserta tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * API: Hapus Data Peserta
 */
function apiDeletePeserta(idPeserta) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Peserta');
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
      if (values[i][0] === idPeserta) {
        const noPeserta = values[i][1];
        const nama = values[i][3];
        sheet.deleteRow(i + 1);

        logActivity('ADMIN', 'DELETE_PESERTA', `Hapus peserta: ${nama} (${noPeserta})`);
        return { success: true, message: `Peserta ${nama} berhasil dihapus.` };
      }
    }
    return { success: false, message: 'Data peserta tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * API: Ambil Seluruh Data Master Cabang Lomba
 */
function apiGetMasterCabangLomba() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Cabang_Lomba') || ss.getSheetByName('Master_Cabang') || ss.getSheetByName('Detail_Cabang');
    if (!sheet) return { success: true, data: [] };

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, data: [] };

    const headers = data[0];
    const idxKode = headers.indexOf('Kode_Cabang') !== -1 ? headers.indexOf('Kode_Cabang') : 0;
    const idxNama = headers.indexOf('Nama_Cabang') !== -1 ? headers.indexOf('Nama_Cabang') : 1;

    let listCabang = [];
    let seen = new Set();

    for (let i = 1; i < data.length; i++) {
      const k = String(data[i][idxKode]).trim();
      const n = String(data[i][idxNama]).trim();
      if (k && !seen.has(k)) {
        seen.add(k);
        listCabang.push({ kodeCabang: k, namaCabang: n ? `${k} - ${n}` : k });
      }
    }
    return { success: true, data: listCabang };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * API: Ambil Opsi Cabang Lomba
 */
function apiGetCabangLombaOptions() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Cabang_Lomba') || 
                ss.getSheetByName('Master_Cabang') || 
                ss.getSheetByName('Detail_Cabang');
                
    let listCabang = [];

    if (sheet) {
      const data = sheet.getDataRange().getValues();
      if (data.length > 1) {
        for (let i = 1; i < data.length; i++) {
          const kode = String(data[i][0] || '').trim();
          const nama = String(data[i][1] || '').trim();
          if (kode) {
            listCabang.push({
              kode: kode,
              nama: nama ? `${kode} - ${nama}` : kode
            });
          }
        }
      }
    }

    if (listCabang.length === 0) {
      const sheetPeserta = ss.getSheetByName('Peserta');
      if (sheetPeserta) {
        const dataP = sheetPeserta.getDataRange().getValues();
        if (dataP.length > 1) {
          const headers = dataP[0].map(h => String(h).toLowerCase().trim());
          let iCab = headers.findIndex(h => h.includes('cabang') || h.includes('kode'));
          if (iCab === -1) iCab = 9;

          let setUnik = new Set();
          for (let i = 1; i < dataP.length; i++) {
            const val = String(dataP[i][iCab] || '').trim();
            if (val) setUnik.add(val);
          }

          setUnik.forEach(c => listCabang.push({ kode: c, nama: c }));
        }
      }
    }

    return { success: true, data: listCabang };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * API: Generate & Acak Nomor Tampil Beserta QR Code
 */
function apiGenerateNomorTampil(kodeCabang) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetPeserta = ss.getSheetByName('Peserta');
    let sheetNomor = ss.getSheetByName('Nomor_Tampil');
    if (!sheetNomor) {
      sheetNomor = ss.insertSheet('Nomor_Tampil');
      sheetNomor.appendRow(['ID_Nomor', 'No_Peserta', 'Kode_Cabang', 'Nomor_Tampil', 'Urutan', 'QR_Url']);
    }

    const dataPeserta = sheetPeserta ? sheetPeserta.getDataRange().getValues() : [];
    if (dataPeserta.length <= 1) {
      return { success: false, message: 'Belum ada data peserta terdaftar!' };
    }

    let pesertaList = [];
    for (let i = 1; i < dataPeserta.length; i++) {
      const row = dataPeserta[i];
      if (kodeCabang === 'ALL' || row[9] === kodeCabang) {
        pesertaList.push({
          noPeserta: row[1],
          kodeCabang: row[9],
          namaPeserta: row[3]
        });
      }
    }

    if (pesertaList.length === 0) {
      return { success: false, message: `Belum ada peserta yang mendaftar pada cabang ${kodeCabang}` };
    }

    for (let i = pesertaList.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [pesertaList[i], pesertaList[j]] = [pesertaList[j], pesertaList[i]];
    }

    const dataNomorLama = sheetNomor.getDataRange().getValues();
    for (let i = dataNomorLama.length - 1; i >= 1; i--) {
      if (kodeCabang === 'ALL' || dataNomorLama[i][2] === kodeCabang) {
        sheetNomor.deleteRow(i + 1);
      }
    }

    pesertaList.forEach((p, idx) => {
      const urutan = idx + 1;
      const nomorTampil = `${p.kodeCabang}-${String(urutan).padStart(3, '0')}`;
      const idNomor = 'NOM-' + Utilities.getUuid().substring(0, 8).toUpperCase();
      const qrUrl = apiGetQRCodeURL(nomorTampil);

      sheetNomor.appendRow([
        idNomor,
        p.noPeserta,
        p.kodeCabang,
        nomorTampil,
        urutan,
        qrUrl
      ]);
    });

    logActivity('ADMIN', 'GENERATE_NOMOR', `Generate nomor tampil cabang: ${kodeCabang}`);
    return { success: true, message: `Berhasil menerbitkan nomor tampil untuk ${pesertaList.length} peserta!` };

  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * API: Ambil Detail Cabang Penilaian
 */
function apiGetDetailCabangPenilaian() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Cabang_Lomba');
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[0]) {
        const aspekList = [];
        for (let col = 5; col <= 10; col++) {
          if (row[col] && String(row[col]).trim() !== '') {
            aspekList.push(String(row[col]).trim());
          }
        }
        result.push({
          kodeCabang: String(row[0]).trim(),
          namaCabang: String(row[1]).trim(),
          kategori: String(row[2]).trim(),
          aspekList: aspekList
        });
      }
    }
    return result;
  } catch (e) {
    return [];
  }
}

/**
 * API: Ambil Data Nomor Tampil (Termasuk Nama Peserta & Kab/Kota)
 */
function apiGetNomorTampil(kodeCabang) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetNomor = ss.getSheetByName('Nomor_Tampil');
    const sheetPeserta = ss.getSheetByName('Peserta');

    if (!sheetNomor) return { success: true, data: [] };

    const dataNomor = sheetNomor.getDataRange().getValues();
    if (dataNomor.length <= 1) return { success: true, data: [] };

    // 1. Buat Mapping Data Peserta (Key: No_Peserta)
    let mapPeserta = {};
    if (sheetPeserta) {
      const dataP = sheetPeserta.getDataRange().getValues();
      if (dataP.length > 1) {
        const hP = dataP[0].map(h => String(h).toLowerCase().trim());
        let iNoP = hP.findIndex(h => h.includes('no_peserta') || h.includes('nopeserta'));
        let iNama = hP.findIndex(h => h.includes('nama_peserta') || h.includes('namapeserta') || h.includes('nama'));
        let iKab = hP.findIndex(h => h.includes('kabupaten') || h.includes('kab_kota') || h.includes('daerah') || h.includes('kab'));

        if (iNoP === -1) iNoP = 1;
        if (iNama === -1) iNama = 3;
        if (iKab === -1) iKab = 2;

        for (let i = 1; i < dataP.length; i++) {
          const noP = String(dataP[i][iNoP] || '').trim();
          if (noP) {
            mapPeserta[noP] = {
              namaPeserta: dataP[i][iNama] || '-',
              kabKota: dataP[i][iKab] || '-'
            };
          }
        }
      }
    }

    // 2. Filter & Gabungkan Data Nomor Tampil
    let filterKode = String(kodeCabang || '').trim();
    if (filterKode.includes(' - ')) {
      filterKode = filterKode.split(' - ')[0].trim();
    }
    filterKode = filterKode.toLowerCase();

    const headersNomor = dataNomor[0].map(h => String(h).toLowerCase().trim());
    let iUrut = headersNomor.findIndex(h => h.includes('urut'));
    let iKode = headersNomor.findIndex(h => h.includes('kode'));
    let iNoPes = headersNomor.findIndex(h => h.includes('peserta'));
    let iNoTampil = headersNomor.findIndex(h => h.includes('tampil'));

    if (iUrut === -1) iUrut = 4;
    if (iKode === -1) iKode = 2;
    if (iNoPes === -1) iNoPes = 1;
    if (iNoTampil === -1) iNoTampil = 3;

    let result = [];
    for (let i = 1; i < dataNomor.length; i++) {
      const rowKode = String(dataNomor[i][iKode] || '').trim().toLowerCase();
      if (!filterKode || filterKode === 'all' || rowKode === filterKode || rowKode.includes(filterKode)) {
        const noPes = String(dataNomor[i][iNoPes] || '').trim();
        const pInfo = mapPeserta[noPes] || { namaPeserta: '-', kabKota: '-' };

        result.push({
          urutan: dataNomor[i][iUrut] || i,
          kodeCabang: dataNomor[i][iKode],
          noPeserta: noPes,
          namaPeserta: pInfo.namaPeserta,
          kabKota: pInfo.kabKota,
          nomorTampil: dataNomor[i][iNoTampil]
        });
      }
    }

    return { success: true, data: result };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * API: Ambil Nilai Juri Spesifik
 */
function apiGetNilaiJuri(nomorTampil, kodeCabang, idJuri) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Penilaian');
    if (!sheet) return { success: false, data: null };
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { success: true, data: null };
    
    const headers = data[0];
    const idxNomor = headers.indexOf('Nomor_Tampil');
    const idxKode = headers.indexOf('Kode_Cabang');
    const idxJuri = headers.indexOf('ID_Juri');
    const idxCatatan = headers.indexOf('Catatan');
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (String(row[idxNomor]) === String(nomorTampil) && 
          String(row[idxKode]) === String(kodeCabang) && 
          String(row[idxJuri]) === String(idJuri)) {
        
        return {
          success: true,
          data: {
            idNilai: row[headers.indexOf('ID_Nilai')],
            nilai1: row[headers.indexOf('Nilai_Aspek1')],
            nilai2: row[headers.indexOf('Nilai_Aspek2')],
            nilai3: row[headers.indexOf('Nilai_Aspek3')],
            nilai4: row[headers.indexOf('Nilai_Aspek4')],
            nilai5: row[headers.indexOf('Nilai_Aspek5')],
            nilai6: row[headers.indexOf('Nilai_Aspek6')],
            catatan: idxCatatan !== -1 ? row[idxCatatan] : ''
          }
        };
      }
    }
    return { success: true, data: null };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * API Controller: Input Nilai Juri (Wrapper)
 */
function apiSubmitNilai(dataNilai) {
  return apiSimpanNilaiJuri(dataNilai);
}

/**
 * API: Simpan / Edit Nilai Juri & Auto Hitung Rekap
 */
function apiSimpanNilaiJuri(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Penilaian');
    if (!sheet) {
      sheet = ss.insertSheet('Penilaian');
      sheet.appendRow(['ID_Nilai', 'Nomor_Tampil', 'Kode_Cabang', 'ID_Juri', 'Nilai_Aspek1', 'Nilai_Aspek2', 'Nilai_Aspek3', 'Nilai_Aspek4', 'Nilai_Aspek5', 'Nilai_Aspek6', 'Total_Nilai', 'Catatan']);
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    const idxID = headers.indexOf('ID_Nilai');
    const idxNomor = headers.indexOf('Nomor_Tampil');
    const idxKode = headers.indexOf('Kode_Cabang');
    const idxJuri = headers.indexOf('ID_Juri');
    const idxN1 = headers.indexOf('Nilai_Aspek1');
    const idxN2 = headers.indexOf('Nilai_Aspek2');
    const idxN3 = headers.indexOf('Nilai_Aspek3');
    const idxN4 = headers.indexOf('Nilai_Aspek4');
    const idxN5 = headers.indexOf('Nilai_Aspek5');
    const idxN6 = headers.indexOf('Nilai_Aspek6');
    const idxTotal = headers.indexOf('Total_Nilai');
    const idxCatatan = headers.indexOf('Catatan');

    const totalNilai = (parseFloat(payload.nilai1)||0) + (parseFloat(payload.nilai2)||0) +
                       (parseFloat(payload.nilai3)||0) + (parseFloat(payload.nilai4)||0) +
                       (parseFloat(payload.nilai5)||0) + (parseFloat(payload.nilai6)||0);

    let rowIndexToUpdate = -1;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (String(row[idxNomor]) === String(payload.nomorTampil) &&
          String(row[idxKode]) === String(payload.kodeCabang) &&
          String(row[idxJuri]) === String(payload.idJuri)) {
        rowIndexToUpdate = i + 1;
        break;
      }
    }

    if (rowIndexToUpdate !== -1) {
      if (idxN1 !== -1) sheet.getRange(rowIndexToUpdate, idxN1 + 1).setValue(payload.nilai1);
      if (idxN2 !== -1) sheet.getRange(rowIndexToUpdate, idxN2 + 1).setValue(payload.nilai2);
      if (idxN3 !== -1) sheet.getRange(rowIndexToUpdate, idxN3 + 1).setValue(payload.nilai3);
      if (idxN4 !== -1) sheet.getRange(rowIndexToUpdate, idxN4 + 1).setValue(payload.nilai4);
      if (idxN5 !== -1) sheet.getRange(rowIndexToUpdate, idxN5 + 1).setValue(payload.nilai5);
      if (idxN6 !== -1) sheet.getRange(rowIndexToUpdate, idxN6 + 1).setValue(payload.nilai6);
      if (idxTotal !== -1) sheet.getRange(rowIndexToUpdate, idxTotal + 1).setValue(totalNilai);
      if (idxCatatan !== -1) sheet.getRange(rowIndexToUpdate, idxCatatan + 1).setValue(payload.catatan || '');

    } else {
      const idNilai = 'NIL-' + Math.random().toString(36).substr(2, 8).toUpperCase();
      const newRow = new Array(headers.length).fill('');
      
      if (idxID !== -1) newRow[idxID] = idNilai;
      if (idxNomor !== -1) newRow[idxNomor] = payload.nomorTampil;
      if (idxKode !== -1) newRow[idxKode] = payload.kodeCabang;
      if (idxJuri !== -1) newRow[idxJuri] = payload.idJuri;
      if (idxN1 !== -1) newRow[idxN1] = payload.nilai1;
      if (idxN2 !== -1) newRow[idxN2] = payload.nilai2;
      if (idxN3 !== -1) newRow[idxN3] = payload.nilai3;
      if (idxN4 !== -1) newRow[idxN4] = payload.nilai4;
      if (idxN5 !== -1) newRow[idxN5] = payload.nilai5;
      if (idxN6 !== -1) newRow[idxN6] = payload.nilai6;
      if (idxTotal !== -1) newRow[idxTotal] = totalNilai;
      if (idxCatatan !== -1) newRow[idxCatatan] = payload.catatan || '';

      sheet.appendRow(newRow);
    }

    // Trigger hitung otomatis rekapitulasi juara di Models.gs
    if (typeof recalculateJuaraCabang === 'function') {
      recalculateJuaraCabang(payload.kodeCabang);
    }

    return { success: true, message: "Nilai juri berhasil disimpan dan direrekap!" };

  } catch (err) {
    return { success: false, message: "Gagal menyimpan: " + err.toString() };
  }
}

/**
 * API: Ambil Hasil Nilai per Cabang & Ranking
 */
function apiGetHasilNilaiCabang(kodeCabang) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetNilai = ss.getSheetByName('Penilaian');
    const sheetNomor = ss.getSheetByName('Nomor_Tampil');
    const sheetPeserta = ss.getSheetByName('Peserta');
    const sheetCabang = ss.getSheetByName('Cabang_Lomba') || ss.getSheetByName('Master_Cabang') || ss.getSheetByName('Detail_Cabang');

    if (!sheetNilai) return { success: true, data: [] };

    const dataNilai = sheetNilai.getDataRange().getValues();
    if (dataNilai.length <= 1) return { success: true, data: [] };

    let mapNamaCabang = {};
    if (sheetCabang) {
      const dataC = sheetCabang.getDataRange().getValues();
      if (dataC.length > 1) {
        const hC = dataC[0];
        const iKodeC = hC.indexOf('Kode_Cabang') !== -1 ? hC.indexOf('Kode_Cabang') : 0;
        const iNamaC = hC.indexOf('Nama_Cabang') !== -1 ? hC.indexOf('Nama_Cabang') : 1;
        for (let i = 1; i < dataC.length; i++) {
          mapNamaCabang[String(dataC[i][iKodeC]).trim()] = String(dataC[i][iNamaC]).trim();
        }
      }
    }

    let mapPesertaInfo = {};
    if (sheetPeserta) {
      const dataP = sheetPeserta.getDataRange().getValues();
      if (dataP.length > 1) {
        const hP = dataP[0];
        const iNoP = hP.indexOf('No_Peserta');
        const iNama = hP.indexOf('Nama_Peserta');
        const iKab = hP.indexOf('Kabupaten_Kota');

        for (let i = 1; i < dataP.length; i++) {
          const row = dataP[i];
          const noP = String(row[iNoP]).trim();
          mapPesertaInfo[noP] = {
            namaPeserta: iNama !== -1 ? row[iNama] : '-',
            kabKota: iKab !== -1 ? row[iKab] : '-'
          };
        }
      }
    }

    let mapNomorTampil = {};
    if (sheetNomor) {
      const dataNomor = sheetNomor.getDataRange().getValues();
      if (dataNomor.length > 1) {
        const hNomor = dataNomor[0];
        const iNoTampil = hNomor.indexOf('Nomor_Tampil');
        const iNoPes = hNomor.indexOf('No_Peserta');
        const iKodeC = hNomor.indexOf('Kode_Cabang');

        for (let i = 1; i < dataNomor.length; i++) {
          const row = dataNomor[i];
          const noTampil = String(row[iNoTampil]).trim();
          const noPeserta = iNoPes !== -1 ? String(row[iNoPes]).trim() : '-';
          const kCab = iKodeC !== -1 ? String(row[iKodeC]).trim() : '';
          const pInfo = mapPesertaInfo[noPeserta] || { namaPeserta: '-', kabKota: '-' };

          mapNomorTampil[noTampil] = {
            noPeserta: noPeserta,
            kodeCabang: kCab,
            namaPeserta: pInfo.namaPeserta,
            kabKota: pInfo.kabKota
          };
        }
      }
    }

    const headersNilai = dataNilai[0];
    const idxNomor = headersNilai.indexOf('Nomor_Tampil');
    const idxKode = headersNilai.indexOf('Kode_Cabang');
    const idxTotal = headersNilai.indexOf('Total_Nilai');
    const idxN1 = headersNilai.indexOf('Nilai_Aspek1');
    const idxN2 = headersNilai.indexOf('Nilai_Aspek2');
    const idxN3 = headersNilai.indexOf('Nilai_Aspek3');
    const idxN4 = headersNilai.indexOf('Nilai_Aspek4');
    const idxN5 = headersNilai.indexOf('Nilai_Aspek5');
    const idxN6 = headersNilai.indexOf('Nilai_Aspek6');

    let rekap = {};
    for (let i = 1; i < dataNilai.length; i++) {
      const row = dataNilai[i];
      const noTampil = String(row[idxNomor]).trim();
      if (!noTampil) continue;

      let kCabang = idxKode !== -1 ? String(row[idxKode]).trim() : '';
      if (!kCabang && mapNomorTampil[noTampil]) {
        kCabang = mapNomorTampil[noTampil].kodeCabang;
      }

      if (kodeCabang && kodeCabang !== 'ALL' && kodeCabang !== '' && kCabang !== kodeCabang) {
        continue;
      }

      let score = 0;
      if (idxTotal !== -1 && row[idxTotal] !== '' && !isNaN(row[idxTotal])) {
        score = parseFloat(row[idxTotal]) || 0;
      } else {
        score = (parseFloat(row[idxN1])||0) + (parseFloat(row[idxN2])||0) + 
                (parseFloat(row[idxN3])||0) + (parseFloat(row[idxN4])||0) + 
                (parseFloat(row[idxN5])||0) + (parseFloat(row[idxN6])||0);
      }

      const key = kCabang + '_' + noTampil;
      if (!rekap[key]) {
        const info = mapNomorTampil[noTampil] || { noPeserta: '-', namaPeserta: '-', kabKota: '-' };
        const namaCab = mapNamaCabang[kCabang] ? `${kCabang} - ${mapNamaCabang[kCabang]}` : (kCabang || '-');

        rekap[key] = {
          kodeCabang: kCabang,
          namaCabang: namaCab,
          nomorTampil: noTampil,
          noPeserta: info.noPeserta,
          namaPeserta: info.namaPeserta,
          kabKota: info.kabKota,
          totalSkor: 0,
          jumlahJuri: 0
        };
      }
      rekap[key].totalSkor += score;
      rekap[key].jumlahJuri += 1;
    }

    let items = Object.values(rekap).map(item => {
      const avgScore = item.jumlahJuri > 0 ? (item.totalSkor / item.jumlahJuri) : 0;
      return {
        kodeCabang: item.kodeCabang,
        namaCabang: item.namaCabang,
        nomorTampil: item.nomorTampil,
        noPeserta: item.noPeserta,
        namaPeserta: item.namaPeserta,
        kabKota: item.kabKota,
        totalNilai: parseFloat(avgScore.toFixed(2))
      };
    });

    items.sort((a, b) => {
      if (a.kodeCabang !== b.kodeCabang) {
        return a.kodeCabang.localeCompare(b.kodeCabang);
      }
      return b.totalNilai - a.totalNilai;
    });

    let currentCabang = '';
    let currentRank = 0;
    items.forEach(item => {
      if (item.kodeCabang !== currentCabang) {
        currentCabang = item.kodeCabang;
        currentRank = 1;
      } else {
        currentRank++;
      }
      item.peringkat = currentRank;
    });

    return { success: true, data: items };

  } catch (err) {
    return { success: false, message: err.toString() };
  }
}