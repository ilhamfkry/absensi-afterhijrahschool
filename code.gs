// ==============================================================================
// KODE BACKEND GOOGLE APPS SCRIPT (FULL BACKEND DATABASE & SYNC)
// AFTER HIJRAH SCHOOL ATTENDANCE SYSTEM
// ==============================================================================

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = e.parameter.action;

  // 1. Ambil Semua Data Master Peserta dari Sheet "MasterPeserta"
  if (action === "getMaster") {
    var sheetMaster = ss.getSheetByName("MasterPeserta");
    if (!sheetMaster) {
      return responseJSON({});
    }
    var data = sheetMaster.getDataRange().getValues();
    var masterObj = {};
    // Skip header row
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][1]) {
        masterObj[data[i][0]] = data[i][1]; // Code: Nama
      }
    }
    return responseJSON(masterObj);
  }

  // 2. Ambil Log Absensi Hari Ini dari Sheet "Absensi"
  if (action === "getLogs") {
    var sheetAbsensi = ss.getSheetByName("Absensi");
    if (!sheetAbsensi) {
      return responseJSON([]);
    }
    var logsData = sheetAbsensi.getDataRange().getValues();
    var logsArr = [];
    for (var j = 1; j < logsData.length; j++) {
      logsArr.push({
        date: logsData[j][0],
        timestamp: logsData[j][1],
        code: logsData[j][2],
        nama: logsData[j][3],
        status: logsData[j][4]
      });
    }
    return responseJSON(logsArr);
  }

  return responseJSON({ status: "Backend Presensi Active" });
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var contents = JSON.parse(e.postData.contents);
    var action = contents.action;

    // A. Simpan/Tambah Master Peserta Baru ke Sheet "MasterPeserta"
    if (action === "addMaster") {
      var sheetMaster = ss.getSheetByName("MasterPeserta");
      if (!sheetMaster) {
        sheetMaster = ss.insertSheet("MasterPeserta");
        sheetMaster.appendRow(["Kode Peserta", "Nama Peserta", "Tanggal Didaftarkan"]);
        sheetMaster.getRange(1, 1, 1, 3).setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
      }
      
      sheetMaster.appendRow([contents.code, contents.nama, new Date().toLocaleDateString('id-ID')]);
      return responseJSON({ result: "success", message: "Master Peserta Tersimpan" });
    }

    // B. Simpan Log Absensi ke Sheet "Absensi"
    if (action === "addAttendance" || !action) {
      var sheetAbsensi = ss.getSheetByName("Absensi");
      if (!sheetAbsensi) {
        sheetAbsensi = ss.insertSheet("Absensi");
        sheetAbsensi.appendRow(["Tanggal", "Waktu", "Kode Peserta", "Nama Peserta", "Status"]);
        sheetAbsensi.getRange(1, 1, 1, 5).setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
      }

      sheetAbsensi.appendRow([
        contents.date,
        contents.timestamp,
        contents.code,
        contents.nama,
        contents.status
      ]);
      return responseJSON({ result: "success", message: "Absensi Tersimpan" });
    }

  } catch (err) {
    return responseJSON({ result: "error", message: err.toString() });
  }
}

function responseJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}