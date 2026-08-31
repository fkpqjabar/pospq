/**
 * Service untuk Menghasilkan Template Laporan & Dokumen Cetak POSPQ
 */

// 1. GENERATE KARTU PESERTA (DADA) & QR CODE
function apiGetKartuPesertaHTML(kodeCabang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nomorSheet = ss.getSheetByName('Nomor_Tampil');
  const pesertaSheet = ss.getSheetByName('Peserta');
  
  const dataNomor = nomorSheet.getDataRange().getValues();
  const dataPeserta = pesertaSheet.getDataRange().getValues();
  
  let cardsHTML = '';
  
  for (let i = 1; i < dataNomor.length; i++) {
    if (dataNomor[i][2] === kodeCabang || kodeCabang === 'ALL') {
      const noPeserta = dataNomor[i][1];
      const nomorTampil = dataNomor[i][3];
      const qrUrl = dataNomor[i][5];
      
      // Cari detail peserta
      const detail = dataPeserta.find(p => p[1] === noPeserta) || [];
      const nama = detail[3] || 'Peserta';
      const daerah = detail[2] || '-';
      const lpq = detail[7] || '-';

      cardsHTML += `
        <div class="card-box">
          <div class="header">
            <h4>POSPQ FKPQ JAWA BARAT</h4>
            <p>KARTU PESERTA LOMBA</p>
          </div>
          <div class="body">
            <div class="nomor-tampil">${nomorTampil}</div>
            <div class="nama">${nama}</div>
            <div class="info"><b>Kab/Kota:</b> ${daerah}</div>
            <div class="info"><b>LPQ:</b> ${lpq}</div>
            <div class="info"><b>Cabang:</b> ${dataNomor[i][2]}</div>
            <div class="qr-container">
              <img src="${qrUrl}" alt="QR Code">
            </div>
          </div>
          <div class="footer">Simpan & Kalungkan Selama Lomba Berlangsung</div>
        </div>
      `;
    }
  }

  return wrapPrintHTML('Kartu Peserta POSPQ', cardsHTML, getKartuCSS());
}

// GENERATE BERITA ACARA & DAFTAR HADIR DEWAN HAKIM
function apiGetBeritaAcaraHTML(kodeCabang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nomorSheet = ss.getSheetByName('Nomor_Tampil');
  const pesertaSheet = ss.getSheetByName('Peserta');

  // 1. Relasi Data Peserta (Key: No_Peserta)
  let mapPeserta = {};
  if (pesertaSheet) {
    const dataP = pesertaSheet.getDataRange().getValues();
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

  // 2. Clean Parameter Kode Cabang
  let rawKode = String(kodeCabang || '').trim();
  let cleanKode = rawKode;
  if (rawKode.includes(' - ')) {
    cleanKode = rawKode.split(' - ')[0].trim();
  }
  const searchKode = cleanKode.toLowerCase();

  let rowsHTML = '';
  let no = 1;

  if (nomorSheet) {
    const dataNomor = nomorSheet.getDataRange().getValues();
    const headersNomor = dataNomor[0].map(h => String(h).toLowerCase().trim());
    
    let iKode = headersNomor.findIndex(h => h.includes('kode'));
    let iNoPes = headersNomor.findIndex(h => h.includes('peserta'));
    let iNoTampil = headersNomor.findIndex(h => h.includes('tampil'));

    if (iKode === -1) iKode = 2;
    if (iNoPes === -1) iNoPes = 1;
    if (iNoTampil === -1) iNoTampil = 3;

    for (let i = 1; i < dataNomor.length; i++) {
      const rowKode = String(dataNomor[i][iKode] || '').trim().toLowerCase();

      if (!searchKode || searchKode === 'all' || rowKode === searchKode || rowKode.includes(searchKode)) {
        const noPeserta = String(dataNomor[i][iNoPes] || '').trim();
        const noTampil = dataNomor[i][iNoTampil] || '-';
        const infoP = mapPeserta[noPeserta] || { namaPeserta: '-', kabKota: '-' };

        rowsHTML += `
          <tr>
            <td style="text-align:center;">${no++}</td>
            <td style="text-align:center; font-weight:bold;">${noTampil}</td>
            <td style="text-align:center;">${noPeserta}</td>
            <td>${infoP.namaPeserta}</td>
            <td>${infoP.kabKota}</td>
            <td style="text-align:center;"></td>
            <td style="text-align:center;"></td>
            <td></td>
          </tr>
        `;
      }
    }
  }

  const content = `
    <div style="text-align:center; margin-bottom: 20px;">
      <h2 style="margin:0; font-size:18px;">BERITA ACARA & DAFTAR HADIR DEWAN HAKIM</h2>
      <h3 style="margin:5px 0; font-size:15px;">POSPQ FKPQ PROVINSI JAWA BARAT</h3>
      <p style="margin:0; font-size:13px;">Cabang Lomba: <b>${cleanKode.toUpperCase() || 'SEMUA CABANG'}</b></p>
    </div>
    
    <table class="report-table" style="width:100%; border-collapse:collapse; font-size:11px;">
      <thead>
        <tr style="background-color: #f2f2f2;">
          <th width="4%" style="border:1px solid #ccc; padding:6px; text-align:center;">No</th>
          <th width="12%" style="border:1px solid #ccc; padding:6px; text-align:center;">No. Tampil</th>
          <th width="14%" style="border:1px solid #ccc; padding:6px; text-align:center;">No. Peserta</th>
          <th width="22%" style="border:1px solid #ccc; padding:6px; text-align:left;">Nama Peserta</th>
          <th width="18%" style="border:1px solid #ccc; padding:6px; text-align:left;">Kabupaten / Kota</th>
          <th width="10%" style="border:1px solid #ccc; padding:6px; text-align:center;">Paraf</th>
          <th width="10%" style="border:1px solid #ccc; padding:6px; text-align:center;">Total Nilai</th>
          <th width="10%" style="border:1px solid #ccc; padding:6px; text-align:center;">Catatan</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHTML || '<tr><td colspan="8" style="text-align:center; padding:10px;">Belum ada peserta terdaftar.</td></tr>'}
      </tbody>
    </table>

    <div style="margin-top: 30px; display: flex; justify-content: space-between; font-size:11px;">
      <div style="text-align:center; width:30%;">
        <p>Hakim 1</p><br><br><br><p>( .................................... )</p>
      </div>
      <div style="text-align:center; width:30%;">
        <p>Hakim 2</p><br><br><br><p>( .................................... )</p>
      </div>
      <div style="text-align:center; width:30%;">
        <p>Hakim 3 / Panitera</p><br><br><br><p>( .................................... )</p>
      </div>
    </div>
  `;

  return wrapPrintHTML('Berita Acara Dewan Hakim', content, getReportCSS());
}

// 3. GENERATE SK PENETAPAN JUARA UMUM & CABANG
function apiGetSKJuaraHTML() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const juaraUmumSheet = ss.getSheetByName('Juara_Umum');
  const dataJuara = juaraUmumSheet.getDataRange().getValues();

  let rowsHTML = '';
  for (let i = 1; i < dataJuara.length; i++) {
    if (dataJuara[i][1]) {
      rowsHTML += `
        <tr>
          <td style="text-align:center; font-weight:bold;">Juara ${dataJuara[i][0]}</td>
          <td><b>${dataJuara[i][1]}</b></td>
          <td style="text-align:center;">${dataJuara[i][2]}</td>
          <td style="text-align:center;">${dataJuara[i][3]}</td>
          <td style="text-align:center; font-weight:bold;">${dataJuara[i][4]}</td>
        </tr>
      `;
    }
  }

  const content = `
    <div style="text-align:center; margin-bottom: 25px;">
      <h3 style="margin:0;">SURAT KEPUTUSAN DEWAN HAKIM POSPQ</h3>
      <h4 style="margin:5px 0;">NOMOR: 044/SK-DH/POSPQ-JABAR/2026</h4>
      <p style="margin:0;">TENTANG PENETAPAN JUARA UMUM POSPQ FKPQ PROVINSI JAWA BARAT</p>
    </div>

    <p style="text-align:justify;">Dewan Hakim POSPQ FKPQ Jawa Barat setelah menimbang dan memperhatikan akumulasi poin dari seluruh cabang lomba, dengan ini menetapkan Daerah Kontingen berikut sebagai Pemenang Juara Umum:</p>

    <table class="report-table">
      <thead>
        <tr>
          <th width="15%">Peringkat</th>
          <th>Kabupaten / Kota</th>
          <th width="20%">Poin Lomba Utama</th>
          <th width="20%">Poin Lomba Lainnya</th>
          <th width="15%">Total Poin</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHTML || '<tr><td colspan="5" style="text-align:center;">Data Juara Umum Belum Tersedia.</td></tr>'}
      </tbody>
    </table>

    <div style="margin-top: 50px; text-align: right; padding-right: 50px;">
      <p>Ditetapkan di: Bandung</p>
      <p>Pada Tanggal: 30 Agustus 2026</p>
      <p><b>Ketua Dewan Hakim POSPQ Jabar</b></p>
      <br><br><br>
      <p><b>( KH. Ahmad Sanusi, M.Ag )</b></p>
    </div>
  `;

  return wrapPrintHTML('SK Juara Umum POSPQ', content, getReportCSS());
}

// UTILITY WRAPPER HTML & CSS
function wrapPrintHTML(title, bodyContent, customCSS) {
  return `
    <!DOCTYPE html>
    <html>
    <head>
      <title>${title}</title>
      <style>
        body { font-family: Arial, sans-serif; color: #333; margin: 20px; }
        @media print {
          .no-print { display: none !important; }
          body { margin: 0; }
        }
        ${customCSS}
      </style>
    </head>
    <body>
      <div class="no-print" style="margin-bottom: 20px; text-align: right;">
        <button onclick="window.print()" style="padding: 10px 20px; background: #059669; color: white; border: none; border-radius: 6px; cursor: pointer; font-weight: bold;">
          Cetak / Simpan PDF
        </button>
      </div>
      ${bodyContent}
    </body>
    </html>
  `;
}

function getKartuCSS() {
  return `
    body { display: flex; flex-wrap: wrap; gap: 15px; justify-content: center; background: #f8fafc; }
    .card-box { width: 280px; border: 2px solid #065f46; border-radius: 12px; background: #fff; overflow: hidden; page-break-inside: avoid; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1); }
    .header { background: #065f46; color: white; text-align: center; padding: 10px; }
    .header h4 { margin: 0; font-size: 14px; }
    .header p { margin: 2px 0 0 0; font-size: 10px; opacity: 0.8; }
    .body { padding: 15px; text-align: center; }
    .nomor-tampil { font-size: 32px; font-weight: bold; color: #047857; margin-bottom: 5px; }
    .nama { font-size: 16px; font-weight: bold; margin-bottom: 10px; color: #1e293b; }
    .info { font-size: 11px; text-align: left; margin-bottom: 3px; color: #475569; }
    .qr-container { margin-top: 10px; }
    .qr-container img { width: 100px; height: 100px; }
    .footer { background: #f1f5f9; text-align: center; font-size: 9px; padding: 6px; color: #64748b; border-top: 1px border #e2e8f0; }
  `;
}

function getReportCSS() {
  return `
    .report-table { width: 100%; border-collapse: collapse; margin-top: 15px; }
    .report-table th, .report-table td { border: 1px solid #94a3b8; padding: 8px 12px; font-size: 12px; }
    .report-table th { background-color: #f1f5f9; text-align: center; }
  `;
}