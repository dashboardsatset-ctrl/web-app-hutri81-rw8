function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Web App HUT RI 81')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// 1. MANAJEMEN DATA KEGIATAN
// ==========================================
function tambahKegiatan(nama, pj, status) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kegiatan");
  sheet.appendRow([new Date(), nama, pj, status]);
  return getKegiatan();
}

function getKegiatan() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kegiatan");
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return []; // Mengabaikan jika hanya ada header
  
  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][1]) { // Memastikan kolom nama kegiatan (Kolom B) tidak kosong
      list.push({ 
        row: i + 1, 
        nama: data[i][1], 
        pj: data[i][2], 
        status: data[i][3] 
      });
    }
  }
  return list;
}

function hapusKegiatanRow(rowNum) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kegiatan");
  if (rowNum <= sheet.getLastRow() && rowNum > 1) {
    sheet.deleteRow(rowNum);
  }
  return getKegiatan();
}

// ==========================================
// 2. MANAJEMEN DATA KEUANGAN
// ==========================================
function tambahKeuangan(keterangan, jenis, jumlah) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Keuangan");
  sheet.appendRow([new Date(), keterangan, jenis.trim().toLowerCase(), Number(jumlah)]);
  return getKeuangan();
}

function getKeuangan() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Keuangan");
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return []; // Mengabaikan jika hanya ada header
  
  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][1]) { // Memastikan kolom keterangan (Kolom B) tidak kosong
      var jenisKas = String(data[i][2]).trim().toLowerCase(); // Membaca Jenis dari Kolom C
      
      list.push({ 
        row: i + 1, 
        keterangan: data[i][1], 
        jenis: jenisKas, 
        jumlah: Number(data[i][3]) // Membaca Jumlah dari Kolom D
      });
    }
  }
  return list;
}

function hapusKeuanganRow(rowNum) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Keuangan");
  if (rowNum <= sheet.getLastRow() && rowNum > 1) {
    sheet.deleteRow(rowNum);
  }
  return getKeuangan();
}
// FUNGSI BARU: Untuk memperbarui status kegiatan langsung di Spreadsheet
function updateStatusKegiatan(rowNum, statusBaru) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kegiatan");
  if (rowNum <= sheet.getLastRow() && rowNum > 1) {
    sheet.getRange(rowNum, 4).setValue(statusBaru); // Kolom 4 adalah kolom Status
  }
  return getKegiatan(); // Mengembalikan data kegiatan terbaru setelah diedit
}

// FUNGSI BARU: Untuk memperbarui data transaksi keuangan di Spreadsheet
function updateKeuanganRow(rowNum, keterangan, jenis, jumlah) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Keuangan");
  if (rowNum <= sheet.getLastRow() && rowNum > 1) {
    // Memperbarui kolom Keterangan (kolom 2), Jenis (kolom 3), dan Jumlah (kolom 4)
    sheet.getRange(rowNum, 2).setValue(keterangan);
    sheet.getRange(rowNum, 3).setValue(jenis.trim().toLowerCase());
    sheet.getRange(rowNum, 4).setValue(Number(jumlah));
  }
  return getKeuangan(); // Mengembalikan data keuangan terbaru setelah diperbarui
}
