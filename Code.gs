/**
 * Aplikasi Bel Sekolah Otomatis v3.0 - Backend Google Apps Script
 * Database: Google Sheets (Jadwal_Bel, Pengaturan, Daftar_Audio)
 * Storage Audio (MP3/WAV/MP4): Google Drive (Folder: Audio_Bel_Sekolah_Otomatis)
 * Fitur v3.0: Input Hari (Centang Multi-Hari) & Generator Jam Otomatis Massal
 */

const AUDIO_FOLDER_NAME = 'Audio_Bel_Sekolah_Otomatis';

function doGet(e) {
  initDatabase();
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Bel Sekolah Otomatis | Nuansa Kementerian Agama')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Mendapatkan atau membuat folder Google Drive khusus file audio bel
 */
function getAudioFolder() {
  const folders = DriveApp.getFoldersByName(AUDIO_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(AUDIO_FOLDER_NAME);
}

/**
 * Inisialisasi Sheet Database & Folder Drive Otomatis
 * Jalankan fungsi ini sekali saat instalasi pertama kali
 */
function initDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Sheet Jadwal_Bel
  let sheetJadwal = ss.getSheetByName('Jadwal_Bel');
  if (!sheetJadwal) {
    sheetJadwal = ss.insertSheet('Jadwal_Bel');
    sheetJadwal.appendRow(['ID', 'Hari', 'Jam', 'Kegiatan', 'Teks_Pengumuman', 'Nada', 'Status']);
    sheetJadwal.getRange('A1:G1').setFontWeight('bold').setBackground('#064E3B').setFontColor('#FFFFFF');
    
    const defaultJadwal = [
      ['JDL-001', 'Senin', '07:00', 'Upacara Bendera', 'Perhatian, bel masuk telah berbunyi. Kepada seluruh siswa-siswi diharapkan segera berbaris di lapangan untuk melaksanakan upacara bendera.', 'chime', 'Aktif'],
      ['JDL-002', 'Senin', '07:45', 'Jam Pelajaran Ke-1', 'Jam pelajaran pertama dimulai. Kepada Bapak Ibu guru dan seluruh siswa dipersilakan memasuki ruang kelas.', 'chime', 'Aktif'],
      ['JDL-003', 'Senin', '09:30', 'Istirahat Pertama', 'Waktu istirahat pertama telah tiba. Selamat beristirahat dan jaga kebersihan lingkungan madrasah.', 'chime', 'Aktif'],
      ['JDL-004', 'Senin', '10:00', 'Masuk Setelah Istirahat', 'Waktu istirahat telah selesai. Kepada seluruh siswa dipersilakan kembali ke ruang kelas masing-masing.', 'chime', 'Aktif'],
      ['JDL-005', 'Senin', '12:00', 'Sholat Dzuhur Berjamaah', 'Waktu sholat Dzuhur telah tiba. Kepada seluruh warga madrasah dipersilakan mengambil air wudhu dan melaksanakan sholat Dzuhur berjamaah.', 'chime', 'Aktif'],
      ['JDL-006', 'Senin', '13:30', 'Pulang Sekolah', 'Jam pelajaran hari ini telah selesai. Kepada seluruh siswa dipersilakan berdoa sebelum pulang dan hati-hati di jalan.', 'chime', 'Aktif'],
      ['JDL-007', 'Selasa', '07:00', 'Pembiasaan & Sholat Dhuha', 'Assalamualaikum warahmatullahi wabarakatuh. Bel masuk telah berbunyi, mari kita awali pagi dengan pembiasaan dan sholat Dhuha berjamaah.', 'chime', 'Aktif'],
      ['JDL-008', 'Rabu', '07:00', 'Bel Masuk Pagi', 'Bel masuk telah berbunyi. Seluruh siswa dipersilakan memasuki ruang kelas dengan tertib.', 'chime', 'Aktif'],
      ['JDL-009', 'Kamis', '07:00', 'Bel Masuk Pagi', 'Bel masuk telah berbunyi. Seluruh siswa dipersilakan memasuki ruang kelas dengan tertib.', 'chime', 'Aktif'],
      ['JDL-010', 'Jumat', '07:00', 'Jumat Berkah & Senam', 'Selamat pagi. Saatnya kegiatan Jumat Berkah dan senam bersama di halaman madrasah.', 'chime', 'Aktif'],
      ['JDL-011', 'Sabtu', '07:00', 'Bel Masuk & Ekstrakurikuler', 'Bel masuk hari Sabtu telah berbunyi. Selamat mengikuti kegiatan belajar dan ekstrakurikuler.', 'chime', 'Aktif']
    ];
    sheetJadwal.getRange(2, 1, defaultJadwal.length, 7).setValues(defaultJadwal);
    sheetJadwal.autoResizeColumns(1, 7);
  }

  // 2. Sheet Pengaturan
  let sheetSetting = ss.getSheetByName('Pengaturan');
  if (!sheetSetting) {
    sheetSetting = ss.insertSheet('Pengaturan');
    sheetSetting.appendRow(['Kunci', 'Nilai']);
    sheetSetting.getRange('A1:B1').setFontWeight('bold').setBackground('#064E3B').setFontColor('#FFFFFF');
    
    const defaultSettings = [
      ['nama_sekolah', 'MIN 2 MADIUN'],
      ['subjudul', 'Kementerian Agama Kabupaten Madiun • Madrasah Mandiri Berprestasi'],
      ['mode_bel', 'Normal'],
      ['running_text', 'Selamat Datang di Sistem Bel Otomatis Madrasah • Mari Wujudkan Budaya Disiplin, Bersih, dan Berprestasi • Jaga Kebersihan Lingkungan Sekolah!']
    ];
    sheetSetting.getRange(2, 1, defaultSettings.length, 2).setValues(defaultSettings);
    sheetSetting.autoResizeColumns(1, 2);
  }

  // 3. Sheet Daftar_Audio (MP3 / WAV / MP4)
  let sheetAudio = ss.getSheetByName('Daftar_Audio');
  if (!sheetAudio) {
    sheetAudio = ss.insertSheet('Daftar_Audio');
    sheetAudio.appendRow(['ID', 'Nama_Nada', 'Nama_File', 'Tipe_MIME', 'File_ID', 'Ukuran_KB', 'Tanggal_Upload']);
    sheetAudio.getRange('A1:G1').setFontWeight('bold').setBackground('#064E3B').setFontColor('#FFFFFF');
    sheetAudio.autoResizeColumns(1, 7);
  }

  // Pastikan folder Drive tersedia
  getAudioFolder();
}

/**
 * Mengambil seluruh data awal (Jadwal + Pengaturan + Pustaka Audio)
 */
function getInitialData() {
  initDatabase();
  return {
    schedules: getSchedules(),
    settings: getSettings(),
    audioFiles: getAudioFiles()
  };
}

/**
 * Mengambil daftar jadwal dari Google Sheets
 */
function getSchedules() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Jadwal_Bel');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
  return data.map(row => ({
    id: row[0],
    hari: row[1],
    jam: row[2],
    kegiatan: row[3],
    teks: row[4],
    nada: row[5] || 'chime',
    status: row[6] || 'Aktif'
  }));
}

/**
 * Menyimpan (Tambah Satuan/Multi-Hari atau Edit) Jadwal
 */
function saveSchedule(item) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Jadwal_Bel');
  const lastRow = sheet.getLastRow();

  if (item.id) {
    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if (ids[i][0] === item.id) {
          sheet.getRange(i + 2, 2, 1, 6).setValues([[
            item.hari,
            "'" + item.jam,
            item.kegiatan,
            item.teks || '',
            item.nada || 'chime',
            item.status || 'Aktif'
          ]]);
          return { success: true, schedules: getSchedules() };
        }
      }
    }
  }

  // Mendukung centang banyak hari sekaligus saat Tambah Jadwal
  const hariList = (Array.isArray(item.hariList) && item.hariList.length > 0)
    ? item.hariList
    : [item.hari];

  const baseTime = new Date().getTime();
  const rowsToInsert = hariList.map((hari, idx) => [
    'JDL-' + String(baseTime + idx).slice(-6) + (idx > 0 ? idx : ''),
    hari,
    "'" + item.jam,
    item.kegiatan,
    item.teks || '',
    item.nada || 'chime',
    item.status || 'Aktif'
  ]);

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rowsToInsert.length, 7).setValues(rowsToInsert);
  return { success: true, count: rowsToInsert.length, schedules: getSchedules() };
}

/**
 * Menyimpan Banyak Jadwal Sekaligus (Input Hari & Jam Otomatis Massal)
 */
function saveSchedulesBatch(items) {
  if (!Array.isArray(items) || items.length === 0) {
    throw new Error('Tidak ada data jadwal untuk disimpan.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Jadwal_Bel');
  const baseTime = new Date().getTime();

  const rowsToInsert = items.map((item, idx) => [
    'JDL-' + String(baseTime).slice(-5) + '-' + (idx + 1),
    item.hari,
    "'" + item.jam,
    item.kegiatan,
    item.teks || '',
    item.nada || 'chime',
    item.status || 'Aktif'
  ]);

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rowsToInsert.length, 7).setValues(rowsToInsert);
  return { success: true, count: rowsToInsert.length, schedules: getSchedules() };
}

/**
 * Menghapus Jadwal berdasarkan ID
 */
function deleteSchedule(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Jadwal_Bel');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) {
      sheet.deleteRow(i + 2);
      return { success: true, schedules: getSchedules() };
    }
  }
  return { success: false };
}

/**
 * Mengubah status Aktif/Nonaktif jadwal secara cepat
 */
function toggleScheduleStatus(id, newStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Jadwal_Bel');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) {
      sheet.getRange(i + 2, 7).setValue(newStatus);
      return { success: true, schedules: getSchedules() };
    }
  }
  return { success: false };
}

/**
 * Mengambil Pengaturan Madrasah
 */
function getSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Pengaturan');
  const lastRow = sheet.getLastRow();
  const settings = {
    nama_sekolah: 'MIN 2 MADIUN',
    subjudul: 'Kementerian Agama • Madrasah Mandiri Berprestasi',
    mode_bel: 'Normal',
    running_text: 'Selamat Datang di Sistem Bel Otomatis Madrasah.'
  };

  if (lastRow >= 2) {
    const data = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
    data.forEach(row => {
      if (row[0]) settings[row[0]] = row[1];
    });
  }
  return settings;
}

/**
 * Menyimpan Pengaturan Madrasah
 */
function saveSettings(newSettings) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Pengaturan');
  const keys = Object.keys(newSettings);
  const lastRow = sheet.getLastRow();
  const existingKeys = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().flat() : [];

  keys.forEach(k => {
    const idx = existingKeys.indexOf(k);
    if (idx !== -1) {
      sheet.getRange(idx + 2, 2).setValue(newSettings[k]);
    } else {
      sheet.appendRow([k, newSettings[k]]);
    }
  });

  return { success: true, settings: getSettings() };
}

/* =========================================================================
 * MANAJEMEN PUSTAKA AUDIO UPLOAD (MP3 / WAV / MP4) VIA GOOGLE DRIVE
 * ========================================================================= */

function getAudioFiles() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Daftar_Audio');
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
  return data.map(row => ({
    id: row[0],
    namaNada: row[1],
    namaFile: row[2],
    mimeType: row[3],
    fileId: row[4],
    ukuranKB: row[5],
    tanggal: row[6]
  }));
}

function uploadAudioFile(payload) {
  if (!payload || !payload.base64Data || !payload.fileName) {
    throw new Error('Data file tidak lengkap.');
  }

  const allowedExt = ['mp3', 'wav', 'mp4'];
  const ext = payload.fileName.split('.').pop().toLowerCase();
  if (allowedExt.indexOf(ext) === -1) {
    throw new Error('Format file tidak didukung. Gunakan file MP3, WAV, atau MP4.');
  }

  let mimeType = payload.mimeType;
  if (!mimeType) {
    if (ext === 'mp3') mimeType = 'audio/mpeg';
    else if (ext === 'wav') mimeType = 'audio/wav';
    else if (ext === 'mp4') mimeType = 'video/mp4';
  }

  const bytes = Utilities.base64Decode(payload.base64Data);
  const blob = Utilities.newBlob(bytes, mimeType, payload.fileName);
  const folder = getAudioFolder();
  const file = folder.createFile(blob);

  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Daftar_Audio');
  if (!sheet) {
    initDatabase();
    sheet = ss.getSheetByName('Daftar_Audio');
  }

  const audioId = 'AUD-' + new Date().getTime().toString().slice(-6);
  const namaNada = (payload.namaNada && payload.namaNada.trim()) ? payload.namaNada.trim() : payload.fileName.replace(/\.[^/.]+$/, '');
  const ukuranKB = Math.round(bytes.length / 1024) + ' KB';
  const tanggal = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');

  sheet.appendRow([
    audioId,
    namaNada,
    payload.fileName,
    mimeType,
    file.getId(),
    ukuranKB,
    tanggal
  ]);

  return {
    success: true,
    audioFiles: getAudioFiles(),
    uploaded: { id: audioId, namaNada: namaNada, fileId: file.getId() }
  };
}

function getAudioBase64(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    return {
      success: true,
      mimeType: blob.getContentType() || 'audio/mpeg',
      base64: base64
    };
  } catch (err) {
    return {
      success: false,
      error: 'File audio tidak ditemukan di Google Drive: ' + err.message
    };
  }
}

function deleteAudioFile(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Daftar_Audio');
  if (!sheet) return { success: false };

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false };

  const data = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === id) {
      const fileId = data[i][4];
      try {
        if (fileId) DriveApp.getFileById(fileId).setTrashed(true);
      } catch (e) {}
      sheet.deleteRow(i + 2);
      return { success: true, audioFiles: getAudioFiles() };
    }
  }
  return { success: false };
}
