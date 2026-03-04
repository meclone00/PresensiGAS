/**
 * KONFIGURASI
 * Ganti dengan ID Spreadsheet Anda
 */
const SPREADSHEET_ID = "1oVkVUE74UPo6M22qMxpHSqhLEkzRDvR3Z22MpD5pbo8";

/**
 * Handle GET Requests
 * Digunakan untuk mengambil data (Read)
 */
function doGet(e) {
  const action = e.parameter.action;

  if (action === "getDatabaseWajah") {
    return sendJSON(getDatabaseWajah());
  }

  return sendJSON({ success: false, message: "Invalid Action" });
}

/**
 * Handle POST Requests
 * Digunakan untuk mengirim data (Write)
 * Menggunakan text/plain untuk menghindari CORS preflight issues
 */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    if (action === "loginAdmin") {
      return sendJSON(loginAdmin(data.username, data.password));
    } else if (action === "simpanSiswa") {
      return sendJSON(simpanSiswa(data.nama, data.nis, data.descriptor));
    } else if (action === "simpanPresensi") {
      return sendJSON(simpanPresensi(data.label));
    }

    return sendJSON({ success: false, message: "Invalid Action" });
  } catch (err) {
    return sendJSON({ success: false, message: "Error: " + err.toString() });
  }
}

/**
 * Helper untuk return JSON Response
 */
function sendJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

/**
 * Fungsi Login Admin
 */
function loginAdmin(username, password) {
  if (username === "admin" && password === "admin") {
    return { success: true };
  }
  return { success: false, message: "Username atau Password salah!" };
}

/**
 * Simpan Data Wajah Siswa (Registrasi)
 */
function simpanSiswa(nama, nis, descriptor) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName("DataSiswa");

    // Cek duplikasi NIS
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][2]) === String(nis)) {
        return { success: false, message: "NIS sudah terdaftar!" };
      }
    }

    // Simpan descriptor sebagai JSON string
    const descriptorStr = JSON.stringify(descriptor);
    sheet.appendRow([new Date(), nama, "'" + nis, descriptorStr]);

    return { success: true, message: "Data siswa berhasil disimpan." };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Ambil Semua Data Wajah untuk Pencocokan (Load saat Presensi)
 */
function getDatabaseWajah() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName("DataSiswa");
    const data = sheet.getDataRange().getValues();

    let labeledDescriptors = [];

    // Skip header (mulai index 1)
    for (let i = 1; i < data.length; i++) {
      const nama = data[i][1];
      const nis = data[i][2];
      const descriptorJson = data[i][3];

      if (descriptorJson) {
        labeledDescriptors.push({
          label: `${nama} (${nis})`,
          descriptor: JSON.parse(descriptorJson),
        });
      }
    }

    return { success: true, data: labeledDescriptors };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

/**
 * Simpan Log Presensi
 */
function simpanPresensi(label) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName("Presensi");

    // Parse Label (Format: "Nama (NIS)")
    const regex = /^(.*)\s\((.*)\)$/;
    const match = label.match(regex);

    let nama = label;
    let nis = "-";

    if (match) {
      nama = match[1];
      nis = match[2];
    }

    // Cek apakah sudah absen hari ini (Opsional)
    const today = new Date().toDateString();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowDate = new Date(data[i][0]).toDateString();
      if (rowDate === today && String(data[i][2]) === String(nis)) {
        return {
          success: true,
          message: `Halo ${nama}, Anda sudah absen hari ini!`,
        };
      }
    }

    sheet.appendRow([new Date(), nama, "'" + nis, "HADIR"]);
    return {
      success: true,
      message: `Presensi Berhasil! Selamat Datang, ${nama}`,
    };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}
