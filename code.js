const SPREADSHEET_ID = '1GOGOh1p7lBLVcgac_6sIuSv4dJi33PePQrLo0r_WhJI';
const SHEET_DB_ADMIN = 'Database Admin';
const SHEET_MHS = 'MHS'; 
const ADMIN_EMAILS = ['yudhasudira@umsu.ac.id'];

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || '';
  if (page === 'dashboard') {
    const email = getEmailAman();
    if (ADMIN_EMAILS.indexOf(email) === -1) {
      return halamanAksesDitolak();
    }
    return HtmlService.createHtmlOutputFromFile('dashboard')
        .setTitle('Dashboard Rekap Presensi')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Form Presensi Manual')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1.0, user-scalable=no');
}

function getEmailAman() {
  try {
    const user = Session.getActiveUser();
    return user ? user.getEmail() : '';
  } catch (error) {
    return '';
  }
}

function halamanAksesDitolak() {
  const html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>Akses Ditolak</title></head>'
    + '<body style="font-family:sans-serif;text-align:center;padding:60px 20px;background:#f8fafc;color:#1e293b">'
    + '<h1 style="color:#dc2626">403 - Akses Ditolak</h1>'
    + '<p>Halaman ini hanya untuk admin yang terdaftar.</p>'
    + '<p>Hubungi admin jika Anda merasa seharusnya punya akses.</p></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('Akses Ditolak');
}

/**
 * Mengambil data mahasiswa dan memetakan Blok berdasarkan rentang baris Angkatan di Kolom G
 */
function getMahasiswaData() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_MHS);
    
    if (!sheet) return { mahasiswa: [], mappingBlok: {} };
    const data = sheet.getDataRange().getValues();
    
    // Mapping Blok berdasarkan rentang baris Kolom G (Index 6)
    const mappingBlok = {
      '2026': ambilNilaiKolom(data, 1, 8, 6),   // Baris 2 s.d 9
      '2025': ambilNilaiKolom(data, 9, 15, 6),  // Baris 10 s.d 16
      '2024': ambilNilaiKolom(data, 16, 22, 6), // Baris 17 s.d 23
      '2023': ambilNilaiKolom(data, 23, 29, 6)  // Baris 24 s.d 30
    };
    
    // Ambil data mahasiswa (NPM di Kolom A / Index 0, Nama di Kolom B / Index 1, Kelas di Kolom M / Index 12)
    const listMahasiswa = [];
    for (let i = 1; i < data.length; i++) {
      const npm = data[i][0] ? data[i][0].toString().trim() : '';
      const nama = data[i][1] ? data[i][1].toString().trim() : '';
      const kelas = data[i][12] ? data[i][12].toString().trim() : '';
      
      if (npm) {
        listMahasiswa.push({ npm, nama, kelas });
      }
    }
    
    return {
      mahasiswa: listMahasiswa,
      mappingBlok: mappingBlok
    };
    
  } catch (error) {
    return { mahasiswa: [], mappingBlok: {} };
  }
}

// Fungsi pembantu untuk mengambil rentang baris pada kolom tertentu tanpa nilai kosong
function ambilNilaiKolom(data, startRow, endRow, colIndex) {
  const hasil = [];
  for (let i = startRow; i <= endRow && i < data.length; i++) {
    const val = data[i][colIndex];
    if (val && val.toString().trim() !== '') {
      hasil.push(val.toString().trim());
    }
  }
  return hasil;
}

/**
 * Menyimpan data presensi manual ke Database Admin
 */
function simpanKeDatabase(form) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DB_ADMIN);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_DB_ADMIN);
    }

    const headers = ['Timestamp', 'NPM', 'Nama Lengkap', 'Angkatan', 'Blok', 'Kelas', 'Tanggal & Waktu Moodle', 'Status', 'Keterangan', 'Status Sinkron'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange("A1:J1").setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);

    let dates = [];
    if (form && Array.isArray(form.tanggalWaktuList)) {
      form.tanggalWaktuList.forEach(function (t) {
        if (t && String(t).trim() !== '') dates.push(t);
      });
    } else if (form && form.tanggalWaktu) {
      dates.push(form.tanggalWaktu);
    }
    if (dates.length === 0) {
      return { status: 'error', message: 'Tanggal & waktu tidak boleh kosong.' };
    }

    const timestamp = new Date();
    const rows = dates.map(function (t) {
      return [
        timestamp,
        form.nim,
        form.nama,
        form.angkatan,
        form.blok,
        form.kelas,
        t,
        form.status,
        form.keterangan,
        'Belum Sinkron'
      ];
    });

    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    return { status: 'success', message: 'Data berhasil disimpan untuk ' + dates.length + ' pertemuan.' };

  } catch (error) {
    return { status: 'error', message: error.message };
  }
}

/**
 * Fungsi untuk melakukan Sinkronisasi / Rekonsiliasi data ke Sheet Moodle ("Moodle")
 */
/**
 * Fungsi untuk melakukan Sinkronisasi / Rekonsiliasi data ke Sheet Moodle
 * Memproses SEMUA baris di Database Admin yang statusnya masih 'Belum Sinkron'
 */
function prosesSinkronisasiMoodle(namaSheetMoodle) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    const sheetAdmin = ss.getSheetByName(SHEET_DB_ADMIN);
    const dataAdmin = sheetAdmin.getDataRange().getValues();

    const sheetMoodle = ss.getSheetByName(namaSheetMoodle);
    if (!sheetMoodle) return "Error: Sheet '" + namaSheetMoodle + "' tidak ditemukan! Cek apakah namanya ada spasi di belakang.";

    // Baris 4 = header tanggal sesi (Kolom A/B/C header non-tanggal, mulai dari kolom E biasanya)
    const HEADER_ROW = 4;
    const headerMoodle = sheetMoodle.getRange(HEADER_ROW, 1, 1, sheetMoodle.getLastColumn()).getValues()[0];
    headerMoodle.forEach((h, idx) => {
    Logger.log('Kolom ' + (idx + 1) + ': nilai="' + h + '" | tipe=' + (h instanceof Date ? 'Date object' : typeof h));
    });

    // Ambil semua NPM di kolom A Moodle (Last name, tapi isinya NPM) untuk pencarian baris
    const lastRowMoodle = sheetMoodle.getLastRow();
    const kolomNpmMoodle = sheetMoodle.getRange(1, 1, lastRowMoodle, 1).getValues();

    let hasilLog = [];
    let jumlahBerhasil = 0;

    // Mulai dari baris 2 (baris 1 = header Database Admin)
    for (let i = 1; i < dataAdmin.length; i++) {
      const row = dataAdmin[i];
      const npmAdmin = row[1] ? row[1].toString().trim() : '';       // Kolom B: NPM
      const tanggalWaktuAdmin = row[6];                              // Kolom G: Tanggal & Waktu Moodle (Date object dari datetime-local)
      const statusHadir = row[7] ? row[7].toString().trim() : '';    // Kolom H: Status
      const keterangan = row[8] ? row[8].toString().trim() : '';     // Kolom I: Keterangan
      const statusSinkron = row[9] ? row[9].toString().trim() : '';  // Kolom J: Status Sinkron

      if (!npmAdmin || statusSinkron === 'Berhasil Sinkron') continue; // Lewati baris kosong / sudah sinkron

      // 1. Cari baris mahasiswa di sheet Moodle berdasarkan NPM (kolom A)
      let targetRow = -1;
      for (let r = 0; r < kolomNpmMoodle.length; r++) {
        const npmMoodle = kolomNpmMoodle[r][0] ? kolomNpmMoodle[r][0].toString().trim() : '';
        if (npmMoodle === npmAdmin) {
          targetRow = r + 1; // Konversi index array ke nomor baris sheet
          break;
        }
      }

      if (targetRow === -1) {
        sheetAdmin.getRange(i + 1, 10).setValue('Gagal: NPM tidak ditemukan di Moodle');
        hasilLog.push('Baris ' + (i + 1) + ': NPM ' + npmAdmin + ' tidak ditemukan.');
        continue;
      }

      // 2. Cari kolom tanggal yang cocok di header (baris 4)
      let targetCol = -1;
      for (let c = 0; c < headerMoodle.length; c++) {
        if (cocokkanTanggal(headerMoodle[c], tanggalWaktuAdmin)) {
          targetCol = c + 1;
          break;
        }
      }

      if (targetCol === -1) {
        sheetAdmin.getRange(i + 1, 10).setValue('Gagal: Tanggal/jam tidak ditemukan di Moodle');
        hasilLog.push('Baris ' + (i + 1) + ': Tanggal ' + tanggalWaktuAdmin + ' tidak cocok header manapun.');
        continue;
      }

      // 3. Tentukan format kode kehadiran Moodle
      let formatMoodle = 'H (1/1)';
      if (statusHadir === 'Late') formatMoodle = 'L (1/1)';
      else if (statusHadir === 'Excused') formatMoodle = 'I (1/1)';

      // 4. Tulis ke sel target
      const targetCell = sheetMoodle.getRange(targetRow, targetCol);
      targetCell.setValue(formatMoodle);
      targetCell.setBackground('#c6dcff'); // Biru muda: penanda hasil sinkron otomatis
      if (keterangan) {
        targetCell.setNote('Keterangan Manual Admin: ' + keterangan);
      }

      // 5. Tandai baris admin sudah sinkron
      sheetAdmin.getRange(i + 1, 10).setValue('Berhasil Sinkron');
      jumlahBerhasil++;
      hasilLog.push('Baris ' + (i + 1) + ': OK -> Moodle baris ' + targetRow + ', kolom ' + targetCol);
    }

    return jumlahBerhasil + ' data berhasil disinkronkan.\n' + hasilLog.join('\n');

  } catch (error) {
    return "Error: " + error.message;
  }
}

/**
 * Membandingkan header tanggal Moodle (teks bebas, misal "4 Mar 2026 9.00AM")
 * dengan Date object dari form.tanggalWaktu (datetime-local), toleransi ke menit terdekat.
 */
const NAMA_BULAN = {
  jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
  jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
};

function cocokkanTanggal(headerValue, tanggalAdmin) {
  if (!headerValue || !tanggalAdmin) return false;

  const tanggalForm = (tanggalAdmin instanceof Date) ? tanggalAdmin : new Date(tanggalAdmin);
  if (isNaN(tanggalForm.getTime())) return false;

  const teksAsli = headerValue.toString();

  // Tangkap: "4 Mar 2026 9.00AM" -> hari, bulan, tahun, jam, menit, AM/PM
  const match = teksAsli.match(/(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})\s+(\d{1,2})\.(\d{2})\s*(AM|PM)/i);
  if (!match) return false;

  const hari = parseInt(match[1], 10);
  const bulanTeks = match[2].toLowerCase().substring(0, 3);
  const tahun = parseInt(match[3], 10);
  let jam = parseInt(match[4], 10);
  const menit = parseInt(match[5], 10);
  const ampm = match[6].toUpperCase();

  const bulan = NAMA_BULAN[bulanTeks];
  if (bulan === undefined) return false;

  // Konversi jam ke format 24 jam
  if (ampm === 'PM' && jam !== 12) jam += 12;
  if (ampm === 'AM' && jam === 12) jam = 0;

  return tahun === tanggalForm.getFullYear() &&
         bulan === tanggalForm.getMonth() &&
         hari === tanggalForm.getDate() &&
         jam === tanggalForm.getHours() &&
         menit === tanggalForm.getMinutes();
}
function testSinkron() {
  const hasil = prosesSinkronisasiMoodle('Moodle');
  Logger.log(hasil);
}

/**
 * Membuat menu custom "Sinkronisasi" di toolbar spreadsheet, muncul otomatis saat sheet dibuka
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sinkronisasi')
    .addItem('Cek', 'jalankanSinkronisasi')
    .addToUi();
}

/**
 * Dipanggil dari menu "Cek" - menjalankan sinkronisasi dan menampilkan hasilnya via popup
 */
function jalankanSinkronisasi() {
  const ui = SpreadsheetApp.getUi();
  const hasil = prosesSinkronisasiMoodle('Moodle');
  ui.alert('Hasil Sinkronisasi', hasil, ui.ButtonSet.OK);
}

function sinkronisasiDariDashboard() {
  if (ADMIN_EMAILS.indexOf(getEmailAman()) === -1) {
    return { status: 'error', message: 'Akses ditolak' };
  }
  try {
    const hasil = prosesSinkronisasiMoodle('Moodle');
    return { status: 'success', message: hasil };
  } catch (error) {
    return { status: 'error', message: error.message };
  }
}

function getDataRekap() {
  if (ADMIN_EMAILS.indexOf(getEmailAman()) === -1) {
    return { manualRecords: [], emailUser: '', error: 'Akses ditolak' };
  }
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetAdmin = ss.getSheetByName(SHEET_DB_ADMIN);
    const manualRecords = [];
    if (sheetAdmin) {
      const adminData = sheetAdmin.getDataRange().getValues();
      const tz = Session.getScriptTimeZone();
      for (let i = 1; i < adminData.length; i++) {
        const row = adminData[i];
        const npm = row[1] ? row[1].toString().trim() : '';
        if (!npm) continue;
        let tanggalKey = '';
        if (row[6] instanceof Date) tanggalKey = Utilities.formatDate(row[6], tz, "yyyy-MM-dd'T'HH:mm");
        else if (row[6]) tanggalKey = String(row[6]).trim();
        manualRecords.push({
          npm: npm,
          nama: row[2] ? row[2].toString().trim() : '',
          angkatan: row[3] ? row[3].toString().trim() : '',
          blok: row[4] ? row[4].toString().trim() : '',
          kelas: row[5] ? row[5].toString().trim() : '',
          tanggalKey: tanggalKey,
          status: row[7] ? row[7].toString().trim() : '',
          keterangan: row[8] ? row[8].toString().trim() : '',
          statusSinkron: row[9] ? row[9].toString().trim() : ''
        });
      }
    }
    return { manualRecords: manualRecords, emailUser: getEmailAman() };
  } catch (error) {
    return { manualRecords: [], emailUser: '', error: error.message };
  }
}

function getDataMoodleSheet() {
  if (ADMIN_EMAILS.indexOf(getEmailAman()) === -1) {
    return { sessionsRaw: [], records: {}, syncedCells: [], namaByNpm: {}, kelas: '', error: 'Akses ditolak' };
  }
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Moodle');
    if (!sheet) return { sessionsRaw: [], records: {}, syncedCells: [], namaByNpm: {}, kelas: '' };
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 4) return { sessionsRaw: [], records: {}, syncedCells: [], namaByNpm: {}, kelas: '' };
    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const backgrounds = sheet.getRange(1, 1, lastRow, lastCol).getBackgrounds();

    let kelas = '';
    const judul = values[1] ? values[1][1] : '';
    if (judul) {
      const segmen = String(judul).split('|');
      kelas = segmen.length > 1 ? segmen[segmen.length - 1].trim() : '';
    }

    const sessionCols = [];
    for (let c = 1; c < lastCol; c++) {
      const h = values[3][c];
      if (h === undefined || h === null) continue;
      const txt = String(h).trim();
      if (!txt) continue;
      const isDate = h instanceof Date || !isNaN(new Date(txt).getTime());
      if (isDate) sessionCols.push(c);
    }
    const sessionsRaw = sessionCols.map(function (c) {
      return values[3][c].toString().trim();
    });

    const colPos = {};
    sessionCols.forEach(function (c, idx) { colPos[c] = idx + 1; });

    const records = {};
    const syncedCells = [];
    const namaByNpm = {};
    for (let r = 4; r < lastRow; r++) {
      const npm = values[r][0] ? values[r][0].toString().trim() : '';
      if (!npm) continue;
      if (values[r][1]) namaByNpm[npm] = String(values[r][1]).toString().trim();
      const perNpm = {};
      for (let c = 1; c < lastCol; c++) {
        if (!colPos[c]) continue;
        const cellVal = values[r][c];
        if (!cellVal) continue;
        const code = cellVal.toString().trim().charAt(0).toUpperCase();
        if (code === 'H' || code === 'L' || code === 'I') perNpm[colPos[c]] = code;
        if (backgrounds[r][c] && backgrounds[r][c].toLowerCase() === '#c6dcff') {
          syncedCells.push(npm + '|' + colPos[c]);
        }
      }
      if (Object.keys(perNpm).length) records[npm] = perNpm;
    }
    return { sessionsRaw: sessionsRaw, records: records, syncedCells: syncedCells, namaByNpm: namaByNpm, kelas: kelas };
  } catch (error) {
    return { sessionsRaw: [], records: {}, syncedCells: [], namaByNpm: {}, kelas: '', error: error.message };
  }
}

