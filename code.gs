/**
 * BACKEND API - KULIAHKU WEB APP
 */
function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("Kuliahku — Dashboard Manajemen Kuliah")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// Helper: Konversi Sheet ke Array of Objects (dengan format Tanggal & Jam yang rapi)
function sheetToObjects(sheetName) {
  const sheet = getSS().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map((row, idx) => {
    let obj = { _rowIndex: idx + 2 };
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        if (h === "JamMulai" || h === "JamSelesai") {
          val = Utilities.formatDate(val, "Asia/Jakarta", "HH:mm");
        } else {
          val = Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd");
        }
      }
      obj[h] = val;
    });
    return obj;
  });
}

// Helper: Generate ID Otomatis [PREFIX]-YYYYMMDD-XXX
function generateSequentialId(sheetName, prefix) {
  const sheet = getSS().getSheetByName(sheetName);
  const todayCompact = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd");
  const fullPrefix = `${prefix}-${todayCompact}-`;
  let maxNum = 0;
  
  if (sheet && sheet.getLastRow() > 1) {
    const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
    ids.forEach(id => {
      const strId = String(id);
      if (strId.startsWith(fullPrefix)) {
        const num = parseInt(strId.replace(fullPrefix, ""), 10);
        if (!isNaN(num) && num > maxNum) maxNum = num;
      }
    });
  }
  return fullPrefix + String(maxNum + 1).padStart(3, "0");
}

// Helper: Upload File Base64 ke Google Drive
function uploadFileToDrive(base64Data, fileName, mimeType, subFolderName) {
  if (!base64Data) return "";
  const rootFolders = DriveApp.getFoldersByName("Kuliahku Media");
  const rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("Kuliahku Media");
  
  let targetFolder = rootFolder;
  if (subFolderName) {
    const subs = rootFolder.getFoldersByName(subFolderName);
    targetFolder = subs.hasNext() ? subs.next() : rootFolder.createFolder(subFolderName);
  }
  
  const rawBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;
  const blob = Utilities.newBlob(Utilities.base64Decode(rawBase64), mimeType, fileName);
  const file = targetFolder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

// 1. AUTENTIKASI LOGIN
function loginUser(username, pin) {
  const ss = getSS();
  if (!ss.getSheetByName("Users")) {
    setupKuliahku();
  }
  const users = sheetToObjects("Users");
  const found = users.find(u => 
    String(u.Username).trim().toLowerCase() === String(username).trim().toLowerCase() &&
    String(u.PIN).trim() === String(pin).trim()
  );
  
  if (!found) {
    return { success: false, message: "Username atau PIN salah!" };
  }
  if (found.Status !== "Aktif") {
    return { success: false, message: "Akun dinonaktifkan oleh Owner." };
  }
  
  return {
    success: true,
    user: {
      username: found.Username,
      nama: found.NamaTampilan,
      role: found.Role,
      limitPengeluaran: Number(found.LimitPengeluaran) || 1500000,
      semesterAktif: found.SemesterAktif || "Semester 1"
    }
  };
}

// 2. AMBIL SEMUA DATA DASHBOARD SEKALIGUS
function getAllDashboardData(requestUser) {
  const ss = getSS();
  if (!ss.getSheetByName("Users")) setupKuliahku();
  
  const users = sheetToObjects("Users").map(u => ({
    Username: u.Username,
    NamaTampilan: u.NamaTampilan,
    Role: u.Role,
    Status: u.Status,
    LimitPengeluaran: u.LimitPengeluaran,
    SemesterAktif: u.SemesterAktif
  }));

  const ownerInfo = users.find(u => u.Role === "Owner") || users[0] || {};

  return {
    success: true,
    config: {
      limitPengeluaran: Number(ownerInfo.LimitPengeluaran) || 1500000,
      semesterAktif: ownerInfo.SemesterAktif || "Semester 1"
    },
    users: requestUser && requestUser.role === "Owner" ? users : [],
    tugas: sheetToObjects("Tugas"),
    jadwal: sheetToObjects("Jadwal"),
    keuangan: sheetToObjects("Keuangan"),
    absensi: sheetToObjects("Absensi"),
    ipk: sheetToObjects("NilaiIPK"),
    catatan: sheetToObjects("Catatan")
  };
}

// 3. OPERASI TUGAS
function saveTugas(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only tidak dapat mengubah data." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Tugas");
    let fileUrl = payload.FileURL || "";
    if (payload.fileData) {
      fileUrl = uploadFileToDrive(payload.fileData, payload.fileName, payload.fileMime, "Lampiran Tugas");
    }

    if (payload.ID) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === payload.ID) {
          sheet.getRange(i + 1, 2, 1, 7).setValues([[
            payload.Judul, payload.MataKuliah, payload.Deskripsi, payload.Prioritas, payload.Deadline, payload.Status, fileUrl
          ]]);
          return { success: true, message: "Tugas diperbarui!" };
        }
      }
    }
    const newId = generateSequentialId("Tugas", "TGS");
    sheet.appendRow([newId, payload.Judul, payload.MataKuliah, payload.Deskripsi, payload.Prioritas, payload.Deadline, payload.Status || "Belum Dikerjakan", fileUrl, user.username]);
    return { success: true, message: "Tugas ditambahkan!", id: newId };
  } finally {
    lock.releaseLock();
  }
}

function updateStatusTugas(id, newStatus, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Tugas");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === id) {
        sheet.getRange(i + 1, 7).setValue(newStatus);
        return { success: true };
      }
    }
    return { success: false, message: "ID tidak ditemukan" };
  } finally {
    lock.releaseLock();
  }
}

// 4. OPERASI JADWAL
function saveJadwal(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Jadwal");
    if (payload.ID) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === payload.ID) {
          sheet.getRange(i + 1, 2, 1, 8).setValues([[
            payload.Tipe, payload.Hari, payload.Tanggal, payload.JamMulai, payload.JamSelesai, payload.MataKuliah, payload.Ruangan, payload.Dosen
          ]]);
          return { success: true, message: "Jadwal diperbarui!" };
        }
      }
    }
    const newId = generateSequentialId("Jadwal", "JDW");
    sheet.appendRow([newId, payload.Tipe, payload.Hari, payload.Tanggal, payload.JamMulai, payload.JamSelesai, payload.MataKuliah, payload.Ruangan, payload.Dosen, user.username]);
    return { success: true, message: "Jadwal disimpan!", id: newId };
  } finally {
    lock.releaseLock();
  }
}

// 5. OPERASI KEUANGAN (TAMBAH & EDIT)
function saveKeuangan(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only tidak dapat mengubah data." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Keuangan");
    let buktiUrl = payload.BuktiURL || "";
    if (payload.fileData) {
      buktiUrl = uploadFileToDrive(payload.fileData, payload.fileName, payload.fileMime, "Bukti Keuangan");
    }

    if (payload.ID) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(payload.ID)) {
          sheet.getRange(i + 1, 2, 1, 6).setValues([[
            payload.Jenis,
            payload.Kategori,
            Number(payload.Nominal),
            payload.Tanggal,
            payload.Catatan,
            buktiUrl
          ]]);
          return { success: true, message: "Transaksi berhasil diperbarui!" };
        }
      }
      return { success: false, message: "ID transaksi tidak ditemukan." };
    }

    const newId = generateSequentialId("Keuangan", "KEU");
    sheet.appendRow([newId, payload.Jenis, payload.Kategori, Number(payload.Nominal), payload.Tanggal, payload.Catatan, buktiUrl, user.username]);
    return { success: true, message: "Transaksi dicatat!", id: newId };
  } finally {
    lock.releaseLock();
  }
}

// 6. OPERASI ABSENSI, IPK & CATATAN
function saveAbsensi(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Absensi");
    const newId = generateSequentialId("Absensi", "ABS");
    sheet.appendRow([newId, payload.MataKuliah, Number(payload.PertemuanKe), payload.Tanggal, payload.Status, payload.Keterangan, user.username]);
    return { success: true, message: "Absensi dicatat!" };
  } finally {
    lock.releaseLock();
  }
}

function saveIPK(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const bobotMap = { "A": 4.0, "AB": 3.5, "B": 3.0, "BC": 2.5, "C": 2.0, "D": 1.0, "E": 0.0 };
    const bobot = bobotMap[payload.NilaiHuruf] !== undefined ? bobotMap[payload.NilaiHuruf] : 0;
    const sheet = getSS().getSheetByName("NilaiIPK");
    const newId = generateSequentialId("NilaiIPK", "IPK");
    sheet.appendRow([newId, payload.Semester, payload.MataKuliah, Number(payload.SKS), payload.NilaiHuruf, bobot, user.username]);
    return { success: true, message: "Nilai mata kuliah ditambahkan!" };
  } finally {
    lock.releaseLock();
  }
}

function saveCatatan(payload, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Catatan");
    const todayStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");
    const newId = generateSequentialId("Catatan", "CTN");
    sheet.appendRow([newId, payload.MataKuliah, payload.Judul, payload.Isi, todayStr, user.username]);
    return { success: true, message: "Catatan disimpan!" };
  } finally {
    lock.releaseLock();
  }
}

// 7. HAPUS DATA UMUM
function deleteRowById(sheetName, id, user) {
  if (user.role === "ViewOnly") return { success: false, message: "Akses View-Only tidak diizinkan menghapus." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName(sheetName);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sheet.deleteRow(i + 1);
        return { success: true, message: "Data berhasil dihapus." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } finally {
    lock.releaseLock();
  }
}

// 8. ADMIN PANEL (KHUSUS OWNER)
function saveUserAccount(payload, user) {
  if (user.role !== "Owner") return { success: false, message: "Hanya Owner yang dapat mengelola akun." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSS().getSheetByName("Users");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase() === String(payload.Username).toLowerCase()) {
        sheet.getRange(i + 1, 2, 1, 4).setValues([[payload.PIN, payload.NamaTampilan, payload.Role, payload.Status]]);
        return { success: true, message: "Akun berhasil diperbarui!" };
      }
    }
    sheet.appendRow([payload.Username, payload.PIN, payload.NamaTampilan, payload.Role, "Aktif", 1500000, "Semester 1"]);
    return { success: true, message: "Akun teman berhasil ditambahkan!" };
  } finally {
    lock.releaseLock();
  }
}

function updateOwnerSettings(limitPengeluaran, semesterAktif, user) {
  if (user.role !== "Owner") return { success: false, message: "Hanya Owner." };
  const sheet = getSS().getSheetByName("Users");
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][3] === "Owner") {
      sheet.getRange(i + 1, 6, 1, 2).setValues([[Number(limitPengeluaran), semesterAktif]]);
      return { success: true, message: "Pengaturan diperbarui!" };
    }
  }
  return { success: false, message: "Owner tidak ditemukan." };
}
