function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);
    
    // Otomatis buat Header Kolom jika Sheet masih kosong
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Tanggal", "Waktu Presensi", "Kode Peserta", "Nama Peserta", "Status Kehadiran"]);
      
      // Styling Header (Opsional)
      var headerRange = sheet.getRange(1, 1, 1, 5);
      headerRange.setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
    }
    
    // Tambah Baris Data Absensi Baru
    sheet.appendRow([
      data.date, 
      data.timestamp, 
      data.code, 
      data.nama, 
      data.status
    ]);
    
    return ContentService.createTextOutput(JSON.stringify({"result": "success"}))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({"result": "error", "message": error.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput("Backend Presensi After Hijrah School Aktif!");
}