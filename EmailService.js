/**
 * Service Pengiriman Email Otomatis via GmailApp
 */

function sendBuktiPendaftaranEmail(emailDestination, dataPeserta) {
  if (!emailDestination) return;

  const subject = `[POSPQ JABAR 2026] Bukti Pendaftaran Santri - ${dataPeserta.namaPeserta}`;
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; padding: 20px; color: #333; max-width: 600px; border: 1px solid #e2e8f0; border-radius: 10px;">
      <div style="background-color: #065f46; color: white; padding: 15px; text-align: center; border-radius: 8px 8px 0 0;">
        <h2 style="margin: 0;">POSPQ FKPQ JAWA BARAT</h2>
        <p style="margin: 5px 0 0 0; font-size: 12px;">Bukti Pendaftaran Santri Terverifikasi</p>
      </div>
      
      <div style="padding: 20px;">
        <p>Assalamu'alaikum Wr. Wb.</p>
        <p>Pendaftaran santri berikut telah berhasil tercatat dalam sistem:</p>
        
        <table style="width: 100%; border-collapse: collapse; margin-top: 15px;">
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>No. Peserta:</b></td><td>${dataPeserta.noPeserta}</td></tr>
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>Nama Santri:</b></td><td>${dataPeserta.namaPeserta}</td></tr>
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>Kabupaten/Kota:</b></td><td>${dataPeserta.kabupatenKota}</td></tr>
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>LPQ:</b></td><td>${dataPeserta.namaLPQ}</td></tr>
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>Cabang Lomba:</b></td><td>${dataPeserta.cabangLomba}</td></tr>
          <tr style="border-b: 1px solid #ddd;"><td style="padding: 8px 0;"><b>Status:</b></td><td><span style="color: green; font-weight: bold;">${dataPeserta.statusVerifikasi}</span></td></tr>
        </table>
        
        <p style="margin-top: 20px;">Silakan koordinasi dengan Admin Kontingen Daerah untuk pencetakan Kartu Dada Peserta.</p>
        <br>
        <p style="margin: 0;">Wassalamu'alaikum Wr. Wb.</p>
        <p style="margin: 5px 0 0 0; font-weight: bold; color: #065f46;">Panitia Pelaksana POSPQ FKPQ Jawa Barat</p>
      </div>
    </div>
  `;

  try {
    GmailApp.sendEmail(emailDestination, subject, '', { htmlBody: htmlBody });
  } catch (e) {
    Logger.log('Gagal mengirim email: ' + e.toString());
  }
}