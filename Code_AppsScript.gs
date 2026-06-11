// ============================================================
// APPS SCRIPT - DATABASE STRUK PEMBAYARAN
// Cara deploy:
// 1. Buka script.google.com → New Project
// 2. Paste semua kode ini, ganti nama project jadi "DB Struk"
// 3. Klik Deploy → New Deployment → Web App
//    - Execute as: Me
//    - Who has access: Anyone
// 4. Klik Deploy → copy URL → tempel ke file HTML
// ============================================================

// Ganti dengan ID Google Spreadsheet Anda
// Cara dapat ID: buka spreadsheet → lihat URL
// https://docs.google.com/spreadsheets/d/[INI_ID_NYA]/edit
const SPREADSHEET_ID = '1L_FeO1W9ln4FrP1CQ_g-kFyMac3abRDYx5Ngkni45qc';
const NAMA_SHEET     = 'Transaksi';

// Header kolom di baris pertama sheet
const HEADERS = [
  'No', 'Waktu Simpan', 'Jenis', 'ID Transaksi', 'No Pelanggan/Sambungan',
  'Nama', 'Tgl Bayar', 'Bulan Tagihan', 'Tagihan (Rp)', 'Denda (Rp)',
  'Lain-Lain (Rp)', 'Admin Bank (Rp)', 'Total Bayar (Rp)',
  'Info Dinamis 1', 'Info Dinamis 2', 'Tgl Stempel'
];

// ---- Fungsi utama menerima POST dari HTML ----
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    simpanKeSheet(data);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'OK', pesan: 'Data berhasil disimpan!' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ERROR', pesan: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ---- Fungsi GET: terima data dari HTML (no-cors pakai query param) ----
function doGet(e) {
  // Kalau ada parameter 'data', simpan ke sheet
  if (e.parameter && e.parameter.data) {
    try {
      const data = JSON.parse(e.parameter.data);
      simpanKeSheet(data);
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'OK', pesan: 'Data berhasil disimpan!' }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ERROR', pesan: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }
  // Tanpa parameter = test koneksi
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'OK', pesan: 'API Struk aktif ✓' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- Simpan data ke sheet ----
function simpanKeSheet(data) {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet   = ss.getSheetByName(NAMA_SHEET);

  // Buat sheet baru kalau belum ada
  if (!sheet) {
    sheet = ss.insertSheet(NAMA_SHEET);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
         .setFontWeight('bold')
         .setBackground('#1d4ed8')
         .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }

  const lastRow = sheet.getLastRow();
  const noUrut  = lastRow; // baris 1 = header, jadi no urut = lastRow

  const baris = [
    noUrut,
    new Date(),                        // Waktu Simpan (otomatis)
    data.jenis        || '',
    data.idTransaksi  || '',
    data.idPelanggan  || '',
    data.nama         || '',
    data.tglBayar     || '',
    data.bulan        || '',
    data.tagihan      || 0,
    data.denda        || 0,
    data.lainLain     || 0,
    data.adminBank    || 0,
    data.totalBayar   || 0,
    data.infoDin1     || '',           // Tarif/Daya (PLN) atau Wilayah (PDAM)
    data.infoDin2     || '',           // Stand Meter (PLN) atau St.Awal-Akhir (PDAM)
    data.tglStempel   || ''
  ];

  sheet.appendRow(baris);

  // Auto format kolom uang (I sampai M = kolom 9-13)
  const barisBaru = sheet.getLastRow();
  sheet.getRange(barisBaru, 9, 1, 5).setNumberFormat('#,##0');
}
