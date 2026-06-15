// Ganti nama sheet jika diperlukan, tapi direkomendasikan biarkan default
const SH_PEGAWAI = 'Pegawai';
const SH_ABSENSI = 'Absensi';
const SH_IZIN = 'Izin';
const SH_ALASAN = 'Master_Alasan';
const SH_KEGIATAN = 'Kegiatan';
const SH_TAMU = 'Buku_Tamu';

function getDoc() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * FUNGSI WAJIB JALANKAN PERTAMA KALI OLEH ADMIN!
 * Berfungsi untuk men-generate otomatis sheet, header, dan akun default Admin.
 */
function setupDatabase() {
  const ss = getDoc();
  
  // 1. Setup Sheet Pegawai
  let shPegawai = ss.getSheetByName(SH_PEGAWAI);
  if (!shPegawai) {
    shPegawai = ss.insertSheet(SH_PEGAWAI);
    shPegawai.appendRow(['ID_Pegawai', 'Nama_Lengkap', 'Username', 'Password', 'Role']);
    // Buat Akun Admin Default
    shPegawai.appendRow(['P01', 'Administrator Master', 'admin', 'admin2026', 'Admin']);
    // Buat Akun Petugas/Peserta Default
    shPegawai.appendRow(['P02', 'Staf Contoh', 'peserta', 'edudigital', 'Petugas']);
  }

  // 2. Setup Sheet Absensi
  let shAbsensi = ss.getSheetByName(SH_ABSENSI);
  if (!shAbsensi) {
    shAbsensi = ss.insertSheet(SH_ABSENSI);
    shAbsensi.appendRow(['ID_Absen', 'Tanggal', 'Username', 'Waktu_Masuk', 'Waktu_Keluar', 'Status']);
  }

  // 3. Setup Sheet Izin
  let shIzin = ss.getSheetByName(SH_IZIN);
  if (!shIzin) {
    shIzin = ss.insertSheet(SH_IZIN);
    shIzin.appendRow(['ID_Izin', 'Tgl_Pengajuan', 'Username', 'Tgl_Mulai', 'Tgl_Selesai', 'Alasan', 'Keterangan', 'Status']);
  }

  // 4. Setup Sheet Master Alasan
  let shAlasan = ss.getSheetByName(SH_ALASAN);
  if (!shAlasan) {
    shAlasan = ss.insertSheet(SH_ALASAN);
    shAlasan.appendRow(['ID_Alasan', 'Kategori']);
    shAlasan.appendRow(['A1', 'Sakit']);
    shAlasan.appendRow(['A2', 'Cuti Tahunan']);
    shAlasan.appendRow(['A3', 'Keperluan Keluarga']);
    shAlasan.appendRow(['A4', 'Dinas Luar']);
  }

  // 5. Setup Sheet Kegiatan
  let shKegiatan = ss.getSheetByName(SH_KEGIATAN);
  if (!shKegiatan) {
    shKegiatan = ss.insertSheet(SH_KEGIATAN);
    shKegiatan.appendRow(['ID_Kegiatan', 'Tanggal', 'Waktu', 'Lokasi', 'Deskripsi', 'Petugas_Input']);
  }

  // 6. Setup Sheet Buku Tamu
  let shTamu = ss.getSheetByName(SH_TAMU);
  if (!shTamu) {
    shTamu = ss.insertSheet(SH_TAMU);
    shTamu.appendRow(['ID_Tamu', 'Tanggal', 'Waktu', 'Nama_Tamu', 'Instansi', 'Tujuan', 'No_HP', 'Petugas_Penerima']);
  }

  return "Setup Database Berhasil! Semua sheet dan akun admin (admin/admin2026) siap.";
}


function doPost(e) {
  // CORS Setting
  const headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS"
  };

  try {
    const action = e.parameter.action;
    const data = JSON.parse(e.parameter.data || "{}");
    let result = { success: false, message: 'Aksi tidak diketahui' };

    switch(action) {
      case 'login': result = procLogin(data); break;
      case 'get_pegawai': result = getRecords(SH_PEGAWAI, ['id', 'nama', 'username', 'password', 'role']); break;
      case 'get_absensi': result = getRecords(SH_ABSENSI, ['id', 'tgl', 'username', 'masuk', 'keluar', 'status']); break;
      case 'get_izin': result = getRecords(SH_IZIN, ['id', 'tgl_aju', 'username', 'tgl_mulai', 'tgl_selesai', 'alasan', 'ket', 'status']); break;
      case 'get_alasan': 
        const alRes = getRecords(SH_ALASAN, ['id', 'kategori']);
        if(alRes.success) result = { success: true, data: alRes.data.map(d => d.kategori) };
        break;
      case 'get_kegiatan': result = getRecords(SH_KEGIATAN, ['id', 'tgl', 'waktu', 'lokasi', 'deskripsi', 'petugas']); break;
      case 'get_tamu': result = getRecords(SH_TAMU, ['id', 'tgl', 'waktu', 'nama', 'instansi', 'tujuan', 'hp', 'petugas']); break;
      
      case 'absen_masuk': result = absenMasuk(data); break;
      case 'absen_keluar': result = absenKeluar(data); break;
      case 'simpan_izin': result = simpanIzin(data); break;
      case 'simpan_kegiatan': result = simpanKegiatan(data); break;
      case 'simpan_tamu': result = simpanTamu(data); break;
      
      case 'update_status_izin': result = updateStatusIzin(data); break;
    }

    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: "Error Server: " + err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Menangani Pre-flight CORS jika browser mengirim metode GET
function doGet(e) {
  return ContentService.createTextOutput("Backend GAS Staf Wabup Berjalan Normal.").setMimeType(ContentService.MimeType.TEXT);
}


function procLogin(data) {
  const sh = getDoc().getSheetByName(SH_PEGAWAI);
  const rows = sh.getDataRange().getValues();
  // Skip header (i=1)
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][2] === data.username && rows[i][3] === data.password) {
      return { 
        success: true, 
        user: { id: rows[i][0], nama: rows[i][1], username: rows[i][2], role: rows[i][4] } 
      };
    }
  }
  return { success: false, message: 'Username atau Password salah!' };
}

function getRecords(sheetName, keys) {
  const sh = getDoc().getSheetByName(sheetName);
  if (!sh) return { success: false, message: 'Sheet tidak ditemukan' };
  const rows = sh.getDataRange().getValues();
  if (rows.length <= 1) return { success: true, data: [] };

  const data = [];
  for (let i = 1; i < rows.length; i++) {
    let obj = {};
    for (let j = 0; j < keys.length; j++) {
      obj[keys[j]] = rows[i][j];
      // Format tanggal jika objek adalah Date
      if (obj[keys[j]] instanceof Date) {
        let d = obj[keys[j]];
        obj[keys[j]] = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      }
    }
    data.push(obj);
  }
  return { success: true, data: data };
}

function getTodayString() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function getTimeString() {
  const d = new Date();
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}


function absenMasuk(data) {
  const sh = getDoc().getSheetByName(SH_ABSENSI);
  const tglToday = getTodayString();
  const rows = sh.getDataRange().getValues();
  
  // Cek apakah sudah absen hari ini
  for(let i=1; i<rows.length; i++) {
    let rawDate = rows[i][1];
    let strDate = (rawDate instanceof Date) ? `${rawDate.getFullYear()}-${String(rawDate.getMonth() + 1).padStart(2, '0')}-${String(rawDate.getDate()).padStart(2, '0')}` : rawDate;
    if (strDate == tglToday && rows[i][2] == data.username) {
      return { success: false, message: 'Anda sudah melakukan absen masuk hari ini!' };
    }
  }

  const id = 'A' + new Date().getTime();
  sh.appendRow([id, tglToday, data.username, getTimeString(), '', 'Hadir']);
  return { success: true, message: 'Berhasil Absen Masuk' };
}

function absenKeluar(data) {
  const sh = getDoc().getSheetByName(SH_ABSENSI);
  const tglToday = getTodayString();
  const rows = sh.getDataRange().getValues();
  
  for(let i=1; i<rows.length; i++) {
    let rawDate = rows[i][1];
    let strDate = (rawDate instanceof Date) ? `${rawDate.getFullYear()}-${String(rawDate.getMonth() + 1).padStart(2, '0')}-${String(rawDate.getDate()).padStart(2, '0')}` : rawDate;
    if (strDate == tglToday && rows[i][2] == data.username) {
      if (rows[i][4] != '') {
        return { success: false, message: 'Anda sudah absen keluar hari ini!' };
      }
      sh.getRange(i + 1, 5).setValue(getTimeString()); // Set Waktu_Keluar
      return { success: true, message: 'Berhasil Absen Keluar' };
    }
  }
  return { success: false, message: 'Anda belum absen masuk hari ini!' };
}

function simpanIzin(data) {
  const sh = getDoc().getSheetByName(SH_IZIN);
  const id = 'I' + new Date().getTime();
  sh.appendRow([id, getTodayString(), data.username, data.mulai, data.selesai, data.alasan, data.ket, 'Menunggu']);
  return { success: true, message: 'Pengajuan Izin berhasil dikirim.' };
}

function simpanKegiatan(data) {
  const sh = getDoc().getSheetByName(SH_KEGIATAN);
  const id = 'K' + new Date().getTime();
  sh.appendRow([id, data.tgl, data.waktu, data.lokasi, data.deskripsi, data.petugas]);
  return { success: true, message: 'Agenda/Kegiatan berhasil disimpan.' };
}

function simpanTamu(data) {
  const sh = getDoc().getSheetByName(SH_TAMU);
  const id = 'T' + new Date().getTime();
  sh.appendRow([id, getTodayString(), getTimeString(), data.nama, data.instansi, data.tujuan, data.hp, data.petugas]);
  return { success: true, message: 'Buku Tamu berhasil diisi.' };
}

function updateStatusIzin(data) {
  const sh = getDoc().getSheetByName(SH_IZIN);
  const rows = sh.getDataRange().getValues();
  for(let i=1; i<rows.length; i++) {
    if(rows[i][0] == data.id) {
      sh.getRange(i + 1, 8).setValue(data.status);
      return { success: true, message: 'Status izin berhasil diupdate.' };
    }
  }
  return { success: false, message: 'Data izin tidak ditemukan.' };
}