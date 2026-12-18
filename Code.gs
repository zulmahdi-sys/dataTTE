/**
 * =========================================================================
 * BACKEND GOOGLE APPS SCRIPT
 * PERMOHONAN PENERBITAN SERTIFIKAT ELEKTRONIK OSD BSSN
 * UNIVERSITAS ISLAM NEGERI AR-RANIRY BANDA ACEH
 * =========================================================================
 * 
 * PETUNJUK PENGGUNAAN:
 * 1. Pastikan project Apps Script memiliki file HTML bernama "index".
 * 2. ID Spreadsheet dan folder arsip sudah diatur di bawah.
 * 3. Deploy -> New deployment -> Web app; jalankan sebagai pemilik project.
 * 4. Atur akses sesuai kebijakan organisasi, lalu gunakan URL deployment pada index.html.
 */

const SHEET_NAME = 'Data_Permohonan';
const UNIT_SHEET_NAME = 'Unit_Kerja';
const PARTICIPANT_SHEET_NAME = 'Data_Peserta_TTE';
const SPREADSHEET_ID = '1EmMgCJutpZ4yBPMRmIBCzaezuXVdhw4evYmXLxCCfyw';
const DRIVE_FOLDER_ID = '1UvD29Yh9EpyIGkZMCbKeMxOWqoPaPwaG';
const ADMIN_PASSWORD = '1122';

/**
 * Inisialisasi Spreadsheet & Header jika belum ada
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = [
      'ID', 'Waktu Daftar', 'Nama', 'NIP', 'NIK', 'Pangkat/Gol', 
      'Jabatan', 'Unit Kerja', 'Instansi', 'Kota', 'Provinsi', 
      'Email UIN', 'No. WhatsApp', 'Status', 'Link Arsip Drive'
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#006837').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateParticipantSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(PARTICIPANT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PARTICIPANT_SHEET_NAME);
  }
  const headers = ['Waktu Input', 'Nama Peserta', 'NIP', 'Jabatan', 'Fakultas/Unit Kerja'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#006837').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Daftar unit kerja dikelola admin pada tab Unit_Kerja, mulai dari sel A2.
 */
function getUnitOptions_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(UNIT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(UNIT_SHEET_NAME);
    sheet.getRange('A1').setValue('Unit Kerja').setFontWeight('bold').setBackground('#006837').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const units = [];
  const seen = Object.create(null);
  values.forEach(function(row) {
    const unit = String(row[0] || '').trim();
    if (!unit) return;
    if (unit.length > 200) {
      throw new Error('Nama unit kerja pada spreadsheet tidak boleh lebih dari 200 karakter.');
    }
    const key = unit.toLocaleLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      units.push(unit);
    }
  });
  return units;
}

/**
 * Mengambil folder arsip Google Drive yang telah dikonfigurasi
 */
function getOrCreateFolder() {
  return DriveApp.getFolderById(DRIVE_FOLDER_ID);
}

/**
 * Menangani request GET (Biasanya untuk cek status API atau fetch data Admin)
 */
function doGet(e) {
  const parameters = e && e.parameter ? e.parameter : {};
  const action = parameters.action;
  
  if (action === 'getData') {
    const pass = parameters.password;
    if (pass !== ADMIN_PASSWORD) {
      return createJsonResponse({ status: 'error', message: 'Password Admin salah!' });
    }
    return getAllData();
  }

  // Jika diakses langsung melalui browser (tanpa Vercel)
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Permohonan Sertifikat Elektronik OSD BSSN - UIN Ar-Raniry')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function apiRequest(request) {
  const response = doPost({
    postData: { contents: JSON.stringify(request || {}) },
    parameter: {}
  });
  return JSON.parse(response.getContent());
}

function validateApplication_(input, unitOptions) {
  const fields = [
    'nama', 'nip', 'nik', 'pangkat', 'jabatan', 'unitKerja',
    'instansi', 'kota', 'provinsi', 'email', 'telepon'
  ];
  const data = {};
  fields.forEach(function(field) {
    data[field] = input[field] == null ? '' : String(input[field]).trim();
    if (!data[field] || data[field].length > 500) {
      throw new Error('Semua kolom wajib diisi dengan panjang yang valid.');
    }
  });
  if (!/^\d{16}$/.test(data.nik)) {
    throw new Error('NIK harus terdiri dari 16 angka.');
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email)) {
    throw new Error('Format alamat email tidak valid.');
  }
  const selectedUnit = unitOptions.filter(function(unit) {
    return unit.toLocaleLowerCase() === data.unitKerja.toLocaleLowerCase();
  })[0];
  if (!selectedUnit) {
    throw new Error('Unit Kerja tidak valid. Muat ulang daftar dan pilih unit yang tersedia.');
  }
  data.unitKerja = selectedUnit;
  return data;
}

function validateParticipant_(input, unitOptions) {
  const data = {
    nama: input.namaPeserta == null ? '' : String(input.namaPeserta).trim(),
    nip: input.nipPeserta == null ? '' : String(input.nipPeserta).trim(),
    jabatan: input.jabatanPeserta == null ? '' : String(input.jabatanPeserta).trim(),
    unitKerja: input.unitKerjaPeserta == null ? '' : String(input.unitKerjaPeserta).trim()
  };
  if (!data.nama || data.nama.length > 200 ||
      !data.nip || data.nip.length > 30 ||
      !data.jabatan || data.jabatan.length > 200 ||
      !data.unitKerja || data.unitKerja.length > 200) {
    throw new Error('Nama, NIP, Jabatan, dan Fakultas/Unit Kerja wajib diisi dengan panjang yang valid.');
  }
  const selectedUnit = unitOptions.filter(function(unit) {
    return unit.toLocaleLowerCase() === data.unitKerja.toLocaleLowerCase();
  })[0];
  if (!selectedUnit) {
    throw new Error('Fakultas/Unit Kerja tidak valid. Muat ulang daftar dan pilih unit yang tersedia.');
  }
  data.unitKerja = selectedUnit;
  return data;
}

function safeCellText_(value) {
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

/**
 * Menangani request POST dari Website (Vercel / HTML Standalone)
 */
function doPost(e) {
  try {
    let data;
    // Menangani payload dari fetch JSON (text/plain agar bebas CORS preflight)
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else {
      data = e.parameter;
    }

    const action = data.action || 'submit';

    if (action === 'login') {
      if (String(data.password) === ADMIN_PASSWORD) {
        return createJsonResponse({ status: 'success', message: 'Login berhasil' });
      } else {
        return createJsonResponse({ status: 'error', message: 'Password tidak sesuai!' });
      }
    }

    if (action === 'getData') {
      if (String(data.password) !== ADMIN_PASSWORD) {
        return createJsonResponse({ status: 'error', message: 'Akses ditolak!' });
      }
      return getAllData();
    }

    if (action === 'getUnits') {
      return createJsonResponse({ status: 'success', data: getUnitOptions_() });
    }

    if (action === 'submitParticipant') {
      const participant = validateParticipant_(data, getUnitOptions_());
      const timestamp = Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
      getOrCreateParticipantSheet_().appendRow([
        timestamp,
        safeCellText_(participant.nama),
        "'" + participant.nip,
        safeCellText_(participant.jabatan),
        safeCellText_(participant.unitKerja)
      ]);
      return createJsonResponse({
        status: 'success',
        message: 'Data peserta berhasil disimpan.'
      });
    }

    if (action === 'submit') {
      data = validateApplication_(data, getUnitOptions_());
      const sheet = getOrCreateSheet();
      const timestamp = new Date();
      const id = 'TTE-' + Utilities.formatDate(timestamp, 'GMT+7', 'yyyyMMdd-HHmmss');
      const formattedDate = Utilities.formatDate(timestamp, 'GMT+7', 'dd/MM/yyyy HH:mm:ss');

      // Buat file arsip biodata ringkas (HTML/TXT) di Google Drive
      let driveUrl = '-';
      try {
        const folder = getOrCreateFolder();
        const safeName = data.nama.replace(/[^a-zA-Z0-9_-]/g, '_');
        const safeNip = data.nip.replace(/[^a-zA-Z0-9_-]/g, '_');
        const fileName = `Rekomendasi_${safeName}_${safeNip}.txt`;
        const fileContent = 
`SURAT REKOMENDASI PERMOHONAN PENERBITAN SERTIFIKAT ELEKTRONIK OSD BSSN
UNIVERSITAS ISLAM NEGERI AR-RANIRY BANDA ACEH
------------------------------------------------------------
ID Pengajuan : ${id}
Waktu Daftar : ${formattedDate}
Nama         : ${data.nama}
NIP          : ${data.nip}
NIK          : ${data.nik}
Pangkat/Gol  : ${data.pangkat}
Jabatan      : ${data.jabatan}
Unit Kerja   : ${data.unitKerja}
Instansi     : ${data.instansi}
Kota         : ${data.kota}
Provinsi     : ${data.provinsi}
Email UIN    : ${data.email}
No. WA/Telp  : ${data.telepon}
------------------------------------------------------------`;
        const file = folder.createFile(fileName, fileContent, MimeType.PLAIN_TEXT);
        driveUrl = file.getUrl();
      } catch (err) {
        driveUrl = 'Gagal membuat arsip: ' + err.message;
      }

      // Simpan ke Google Sheets (pakai tanda kutip satu ' agar angka NIP/NIK tidak berubah menjadi scientific notation)
      const rowData = [
        id,
        formattedDate,
        safeCellText_(data.nama),
        "'" + data.nip,
        "'" + data.nik,
        safeCellText_(data.pangkat),
        safeCellText_(data.jabatan),
        safeCellText_(data.unitKerja),
        safeCellText_(data.instansi),
        safeCellText_(data.kota),
        safeCellText_(data.provinsi),
        safeCellText_(data.email),
        "'" + data.telepon,
        'Terdaftar',
        driveUrl
      ];

      sheet.appendRow(rowData);

      const driveWarning = driveUrl.indexOf('Gagal membuat arsip:') === 0
        ? driveUrl
        : '';
      return createJsonResponse({
        status: 'success',
        message: driveWarning
          ? 'Data tersimpan di Google Sheets, tetapi arsip Drive gagal dibuat.'
          : 'Data berhasil disimpan ke Google Sheets & Google Drive!',
        id: id,
        timestamp: formattedDate,
        driveUrl: driveUrl,
        warning: driveWarning
      });
    }

    return createJsonResponse({ status: 'error', message: 'Aksi tidak dikenal' });
  } catch (error) {
    return createJsonResponse({ status: 'error', message: error.toString() });
  }
}

/**
 * Mengambil seluruh data dari Spreadsheet untuk Dashboard Admin
 */
function getAllData() {
  const sheet = getOrCreateSheet();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) {
    return createJsonResponse({ status: 'success', data: [] });
  }

  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    result.push({
      id: r[0],
      timestamp: r[1],
      nama: r[2],
      nip: String(r[3]).replace(/^'/, ''),
      nik: String(r[4]).replace(/^'/, ''),
      pangkat: r[5],
      jabatan: r[6],
      unitKerja: r[7],
      instansi: r[8],
      kota: r[9],
      provinsi: r[10],
      email: r[11],
      telepon: String(r[12]).replace(/^'/, ''),
      status: r[13],
      driveUrl: r[14]
    });
  }

  // Balik urutan agar data terbaru di atas
  result.reverse();
  return createJsonResponse({ status: 'success', data: result });
}

/**
 * Helper untuk mengembalikan response JSON
 */
function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}