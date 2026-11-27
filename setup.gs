/**
 * SETUP OTOMATIS DATABASE & GOOGLE DRIVE - KULIAHKU
 * Jalankan fungsi setupKuliahku() satu kali dari editor Apps Script.
 */
function setupKuliahku() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Buat atau ambil Folder Utama Google Drive
  const folderName = "Kuliahku Media";
  let mainFolder;
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    mainFolder = folders.next();
  } else {
    mainFolder = DriveApp.createFolder(folderName);
    mainFolder.createFolder("Lampiran Tugas");
    mainFolder.createFolder("Bukti Keuangan");
  }

  // 2. Definisi 7 Sheet Database (tanpa spasi/underscore)
  const schemas = {
    Users: ["Username", "PIN", "NamaTampilan", "Role", "Status", "LimitPengeluaran", "SemesterAktif"],
    Tugas: ["ID", "Judul", "MataKuliah", "Deskripsi", "Prioritas", "Deadline", "Status", "FileURL", "CreatedBy"],
    Jadwal: ["ID", "Tipe", "Hari", "Tanggal", "JamMulai", "JamSelesai", "MataKuliah", "Ruangan", "Dosen", "CreatedBy"],
    Keuangan: ["ID", "Jenis", "Kategori", "Nominal", "Tanggal", "Catatan", "BuktiURL", "CreatedBy"],
    Absensi: ["ID", "MataKuliah", "PertemuanKe", "Tanggal", "Status", "Keterangan", "CreatedBy"],
    NilaiIPK: ["ID", "Semester", "MataKuliah", "SKS", "NilaiHuruf", "Bobot", "CreatedBy"],
    Catatan: ["ID", "MataKuliah", "Judul", "Isi", "TanggalUpdate", "CreatedBy"]
  };

  Object.keys(schemas).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headers = schemas[sheetName];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground("#635BFF")
        .setFontColor("#FFFFFF")
        .setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  });

  // Hapus Sheet1 bawaan jika masih kosong
  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  // 3. Seed Data Awal (Jika baru pertama kali dibuat)
  const userSheet = ss.getSheetByName("Users");
  if (userSheet.getLastRow() === 1) {
    userSheet.appendRow(["admin", "1234", "Mahasiswa Utama", "Owner", "Aktif", 1500000, "Semester 1"]);
    userSheet.appendRow(["teman", "1111", "Rekan Sekelas", "ViewOnly", "Aktif", 1500000, "Semester 1"]);
  }

  const todayStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd");
  const compactDate = todayStr.replace(/-/g, "");

  const tugasSheet = ss.getSheetByName("Tugas");
  if (tugasSheet.getLastRow() === 1) {
    tugasSheet.appendRow([`TGS-${compactDate}-001`, "Laporan Praktikum Algoritma", "Algoritma & Pemrograman", "Buat flowchart dan source code C++", "Tinggi", `${todayStr}T23:59`, "Proses", "", "admin"]);
    tugasSheet.appendRow([`TGS-${compactDate}-002`, "Resume Logika Matematika", "Logika Matematika", "Rangkum tabel kebenaran bab 2", "Sedang", `${todayStr}T17:00`, "Belum Dikerjakan", "", "admin"]);
  }

  const jadwalSheet = ss.getSheetByName("Jadwal");
  if (jadwalSheet.getLastRow() === 1) {
    const hariIni = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"][new Date().getDay()];
    jadwalSheet.appendRow([`JDW-${compactDate}-001`, "Rutin", hariIni, "", "08:00", "10:30", "Algoritma & Pemrograman", "Lab Komputer 2", "Pak Budi", "admin"]);
    jadwalSheet.appendRow([`JDW-${compactDate}-002`, "Rutin", hariIni, "", "13:00", "15:00", "Kalkulus I", "Gedung A R.304", "Bu Sari", "admin"]);
  }

  const keuSheet = ss.getSheetByName("Keuangan");
  if (keuSheet.getLastRow() === 1) {
    keuSheet.appendRow([`KEU-${compactDate}-001`, "Pemasukan", "Uang Saku", 1500000, todayStr, "Kiriman bulanan", "", "admin"]);
    keuSheet.appendRow([`KEU-${compactDate}-002`, "Pengeluaran", "Makan & Minum", 35000, todayStr, "Makan siang kantin & kopi", "", "admin"]);
    keuSheet.appendRow([`KEU-${compactDate}-003`, "Pengeluaran", "Kebutuhan Kuliah", 45000, todayStr, "Print modul & jilid", "", "admin"]);
  }

  const absenSheet = ss.getSheetByName("Absensi");
  if (absenSheet.getLastRow() === 1) {
    absenSheet.appendRow([`ABS-${compactDate}-001`, "Algoritma & Pemrograman", 1, todayStr, "Hadir", "Tepat waktu", "admin"]);
    absenSheet.appendRow([`ABS-${compactDate}-002`, "Kalkulus I", 1, todayStr, "Hadir", "", "admin"]);
  }

  const ipkSheet = ss.getSheetByName("NilaiIPK");
  if (ipkSheet.getLastRow() === 1) {
    ipkSheet.appendRow([`IPK-${compactDate}-001`, "Semester 1", "Algoritma & Pemrograman", 4, "A", 4.0, "admin"]);
    ipkSheet.appendRow([`IPK-${compactDate}-002`, "Semester 1", "Kalkulus I", 3, "AB", 3.5, "admin"]);
  }

  const catSheet = ss.getSheetByName("Catatan");
  if (catSheet.getLastRow() === 1) {
    catSheet.appendRow([`CTN-${compactDate}-001`, "Algoritma & Pemrograman", "Catatan Pointer & Array", "Array menyimpan elemen bertipe sama secara berurutan di memori.", todayStr, "admin"]);
  }

  Logger.log("Setup Kuliahku selesai! Folder Drive ID: " + mainFolder.getId());
  return { success: true, message: "Database & Folder Drive Kuliahku berhasil diinisialisasi!" };
}
