/**
 * ABSENKU - Main Server Script (JSON API Mode)
 * Architecture: Google Apps Script Web App JSON API for Vercel Hybrid Proxy
 */

/**
 * Helper: Bungkus response sukses dalam format JSON standar
 */
function jsonSuccess(data) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'success', data: data }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Helper: Bungkus response error dalam format JSON standar
 */
function jsonError(message) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'error', message: message || 'Terjadi kesalahan pada server.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Dispatcher terpusat untuk seluruh action API
 */
function dispatchAction(action, payload) {
  const data = payload || {};

  switch (action) {
    case 'ping':
    case 'health':
      return {
        service: 'AbsenKu GAS API',
        healthy: true,
        timestamp: new Date().toISOString()
      };

    case 'setupDatabase':
      return setupDatabase();

    case 'recordQuickAbsen':
      return recordQuickAbsen(typeof data === 'string' ? data : data.type);

    case 'getDashboardData':
      return getDashboardData(typeof data === 'string' ? data : data.periode);

    case 'processBulkRawAbsensi':
      return processBulkRawAbsensi(data);

    case 'saveMonthlyParameters':
      return saveMonthlyParameters(data);

    case 'submitPengajuanKhusus':
      return submitPengajuanKhusus(data);

    case 'getYearlyTrendData':
      return getYearlyTrendData(typeof data === 'number' || typeof data === 'string' ? data : data.year);

    default:
      throw new Error('Action tidak dikenal: ' + action);
  }
}

/**
 * HTTP GET Handler (Health check & pembacaan data via query parameter)
 * Contoh: ?action=getDashboardData&periode=2026-12
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action || 'health';
    const result = dispatchAction(action, params);
    return jsonSuccess(result);
  } catch (err) {
    return jsonError(err && err.message ? err.message : String(err));
  }
}

/**
 * HTTP POST Handler (API Router utama untuk request dari Vercel Proxy)
 * Body JSON: { "action": "...", "payload": { ... } }
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Request body kosong.');
    }

    let body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      throw new Error('Format JSON request tidak valid.');
    }

    const action = body && body.action ? String(body.action).trim() : '';
    if (!action) {
      throw new Error('Parameter "action" wajib diisi.');
    }

    const result = dispatchAction(action, body.payload);
    return jsonSuccess(result);
  } catch (err) {
    return jsonError(err && err.message ? err.message : String(err));
  }
}

/**
 * Helper: Ambil Spreadsheet Aktif dengan Fallback Script Properties
 */
function getActiveSpreadsheetSafely() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    try {
      const propId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
      if (propId) {
        ss = SpreadsheetApp.openById(propId);
      }
    } catch (e) {
      console.warn("Gagal membuka spreadsheet via ID: " + e.message);
    }
  }
  return ss;
}

/**
 * Helper: Cari Sheet dengan nama toleran spasi, huruf besar/kecil, dan alias
 */
function getSheetSafely(ss, preferredName, aliases) {
  if (!ss) return null;
  let sheet = ss.getSheetByName(preferredName);
  if (sheet) return sheet;

  const allSheets = ss.getSheets();
  const searchTargets = [preferredName.toLowerCase(), ...(aliases || []).map(a => a.toLowerCase())];

  for (let i = 0; i < allSheets.length; i++) {
    const rawName = allSheets[i].getName().trim().toLowerCase();
    const cleanName = rawName.replace(/[\s_]+/g, '');
    for (let j = 0; j < searchTargets.length; j++) {
      const target = searchTargets[j];
      const targetClean = target.replace(/[\s_]+/g, '');
      if (rawName === target || cleanName === targetClean) {
        return allSheets[i];
      }
    }
  }
  return null;
}

/**
 * Helper: Normalisasi angka (mengatasi format Indonesia koma/titik/persen)
 */
function parseNumberSafe(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const str = String(val).replace(/[^0-9.,-]/g, '').replace(',', '.');
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

/**
 * Helper: Ekstrak Periode YYYY-MM dari cell (mendukung Date object maupun string)
 */
function extractPeriode(valPeriode, valTanggal) {
  const tz = Session.getScriptTimeZone() || "GMT+8";
  
  if (valPeriode instanceof Date && !isNaN(valPeriode.getTime())) {
    return Utilities.formatDate(valPeriode, tz, "yyyy-MM");
  }
  if (valPeriode) {
    const s = String(valPeriode).trim();
    if (/^\d{4}-\d{2}$/.test(s)) return s;
    const m = s.match(/^(\d{4})[-/](\d{1,2})/);
    if (m) return m[1] + '-' + m[2].padStart(2, '0');
    const m3 = s.match(/^(\d{1,2})[-/](\d{4})/);
    if (m3) return m3[2] + '-' + m3[1].padStart(2, '0');
  }

  // Fallback ke kolom tanggal jika kolom periode kosong
  if (valTanggal instanceof Date && !isNaN(valTanggal.getTime())) {
    return Utilities.formatDate(valTanggal, tz, "yyyy-MM");
  }
  if (valTanggal) {
    const s = String(valTanggal).trim();
    const m1 = s.match(/^(\d{4})[-/](\d{1,2})/);
    if (m1) return m1[1] + '-' + m1[2].padStart(2, '0');
    const m2 = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if (m2) return m2[3] + '-' + m2[2].padStart(2, '0');
  }
  return '';
}

/**
 * Helper: Format Tanggal ke yyyy-MM-dd
 */
function formatTanggalCell(val, displayVal) {
  const tz = Session.getScriptTimeZone() || "GMT+8";
  if (displayVal && typeof displayVal === 'string') {
    const s = displayVal.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd");
  }
  return val ? String(val).trim() : '-';
}

/**
 * Helper: Format Waktu ke HH:mm
 */
function formatWaktuCell(val, displayVal) {
  const tz = Session.getScriptTimeZone() || "GMT+8";
  if (displayVal && typeof displayVal === 'string') {
    const s = displayVal.trim();
    if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) {
      const parts = s.split(':');
      return parts[0].padStart(2, '0') + ':' + parts[1].padStart(2, '0');
    }
  }
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, "HH:mm");
  }
  if (val && typeof val === 'string' && val.includes(':')) {
    const parts = val.trim().split(':');
    if (parts.length >= 2 && !isNaN(Number(parts[0])) && !isNaN(Number(parts[1]))) {
      return parts[0].padStart(2, '0') + ':' + parts[1].padStart(2, '0');
    }
  }
  return val && String(val).trim() !== '' ? String(val).trim() : '-';
}

/**
 * Helper: Ambil daftar tanggal hari libur (YYYY-MM-DD) dari range E46:E80 pada sheet "potongan"
 */
function getHolidayDatesSet(ss, targetPeriode) {
  const liburDates = new Set();
  let totHariLibur = 0;
  const sheetPotongan = getSheetSafely(ss, 'potongan', []);
  if (!sheetPotongan) {
    return { liburDates: liburDates, totHariLibur: 0 };
  }

  const liburDisp = sheetPotongan.getRange('E46:E80').getDisplayValues();
  const liburRaw = sheetPotongan.getRange('E46:E80').getValues();
  const filterPeriode = String(targetPeriode || '').trim();

  for (let i = 0; i < liburDisp.length; i++) {
    const rawVal = liburRaw[i] ? liburRaw[i][0] : '';
    const dispVal = liburDisp[i] ? String(liburDisp[i][0] || '').trim() : '';
    if ((rawVal === '' || rawVal === null || rawVal === undefined) && !dispVal) continue;

    const tglLibur = formatTanggalCell(rawVal, dispVal);
    if (/^\d{4}-\d{2}-\d{2}$/.test(tglLibur)) {
      const liburPeriode = extractPeriode(tglLibur, null);
      if (!filterPeriode || liburPeriode === filterPeriode) {
        if (!liburDates.has(tglLibur)) {
          liburDates.add(tglLibur);
          totHariLibur++;
        }
      }
    } else if (typeof rawVal === 'number' && !isNaN(rawVal) && rawVal > 0 && !filterPeriode) {
      totHariLibur += rawVal;
    }
  }

  return { liburDates: liburDates, totHariLibur: totHariLibur };
}

/**
 * Helper: Ambil daftar tanggal hari kerja (YYYY-MM-DD) dalam range [start, end]
 * Mengecualikan hari Sabtu, Minggu, dan daftar tanggal hari libur jika tersedia.
 */
function getDatesInRange(startDateStr, endDateStr, liburDates) {
  const dates = [];
  if (!startDateStr || !endDateStr) return dates;
  const curr = new Date(startDateStr + 'T00:00:00');
  const end = new Date(endDateStr + 'T00:00:00');
  if (isNaN(curr.getTime()) || isNaN(end.getTime())) return [startDateStr];

  while (curr <= end) {
    const dayOfWeek = curr.getDay();
    if (dayOfWeek !== 0 && dayOfWeek !== 6) {
      const y = curr.getFullYear();
      const m = String(curr.getMonth() + 1).padStart(2, '0');
      const d = String(curr.getDate()).padStart(2, '0');
      const dateStr = `${y}-${m}-${d}`;
      if (!liburDates || !liburDates.has(dateStr)) {
        dates.push(dateStr);
      }
    }
    curr.setDate(curr.getDate() + 1);
  }
  return dates;
}

/**
 * Helper: Bangun daftar tanggal hari kerja berurutan untuk satu bulan (YYYY-MM)
 * Otomatis melompati hari Sabtu, Minggu, dan tanggal hari libur.
 */
function getWorkingDatesForMonth(periodeStr, liburDates) {
  const match = String(periodeStr || '').match(/^(\d{4})-(\d{2})$/);
  if (!match) return [];
  const year = parseInt(match[1], 10);
  const month = parseInt(match[2], 10);
  const daysInMonth = new Date(year, month, 0).getDate();
  const workingDates = [];

  for (let d = 1; d <= daysInMonth; d++) {
    const dateObj = new Date(year, month - 1, d);
    const dayOfWeek = dateObj.getDay();
    if (dayOfWeek === 0 || dayOfWeek === 6) continue;

    const dateStr = `${match[1]}-${match[2]}-${String(d).padStart(2, '0')}`;
    if (liburDates && liburDates.has(dateStr)) continue;
    workingDates.push(dateStr);
  }
  return workingDates;
}

/**
 * Helper: Update status dan potongan di Log_Absensi untuk periode pengajuan
 */
function applyPengajuanToLogAbsensi(ss, tglMulai, tglSelesai, jenis, alasan) {
  let sheetLog = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
  if (!sheetLog) return;

  const logData = sheetLog.getDataRange().getValues();
  const dispData = sheetLog.getDataRange().getDisplayValues();
  if (logData.length <= 1) return;

  const headers = logData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
  const colTanggal = headers.findIndex(h => h.includes('tanggal') || h.includes('tgl')) !== -1 ? headers.findIndex(h => h.includes('tanggal') || h.includes('tgl')) : 2;
  const colStatus = headers.findIndex(h => h.includes('status')) !== -1 ? headers.findIndex(h => h.includes('status')) : 6;
  const colTerlambat = headers.findIndex(h => h.includes('terlambat')) !== -1 ? headers.findIndex(h => h.includes('terlambat')) : 7;
  const colPotongan = headers.findIndex(h => h.includes('potongan')) !== -1 ? headers.findIndex(h => h.includes('potongan')) : 8;
  const colKeterangan = headers.findIndex(h => h.includes('keterangan')) !== -1 ? headers.findIndex(h => h.includes('keterangan')) : 9;

  for (let i = 1; i < logData.length; i++) {
    const rowTgl = formatTanggalCell(logData[i][colTanggal], dispData[i] ? dispData[i][colTanggal] : null);
    if (rowTgl >= tglMulai && rowTgl <= tglSelesai) {
      const rowIdx = i + 1;
      if (jenis === 'Cuti') {
        sheetLog.getRange(rowIdx, colStatus + 1).setValue('Cuti');
        sheetLog.getRange(rowIdx, colTerlambat + 1).setValue(0);
        sheetLog.getRange(rowIdx, colPotongan + 1).setValue(0);
        sheetLog.getRange(rowIdx, colKeterangan + 1).setValue('Cuti: ' + (alasan || ''));
      } else if (jenis === 'Dinas Luar') {
        const curStatus = String(logData[i][colStatus] || '').trim();
        if (!curStatus || curStatus === 'Tanpa Keterangan' || curStatus === '-') {
          sheetLog.getRange(rowIdx, colStatus + 1).setValue('Dinas Luar');
          sheetLog.getRange(rowIdx, colTerlambat + 1).setValue(0);
          sheetLog.getRange(rowIdx, colPotongan + 1).setValue(0);
        }
        sheetLog.getRange(rowIdx, colKeterangan + 1).setValue('Dinas Luar: ' + (alasan || ''));
      }
    }
  }
}

/**
 * Setup Database & Auto-Build Sheets Header
 */
function setupDatabase() {
  const ss = getActiveSpreadsheetSafely();
  if (!ss) return { success: false, message: "Spreadsheet aktif tidak ditemukan." };
  
  // Sheet Log_Absensi
  let sheetLog = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
  if (!sheetLog) {
    sheetLog = ss.insertSheet('Log_Absensi');
    sheetLog.appendRow([
      'ID_Absen', 'Periode', 'Tanggal', 'Waktu_Masuk', 'Waktu_Pulang', 
      'Durasi_Kerja', 'Status_Kehadiran', 'Menit_Terlambat', 'Persen_Potongan_Disiplin', 'Keterangan'
    ]);
    sheetLog.getRange("1:1").setFontWeight("bold").setBackground("#FFEA93");
  }

  // Sheet Data_Bulanan
  let sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan']);
  if (!sheetBulanan) {
    sheetBulanan = ss.insertSheet('Data_Bulanan');
    sheetBulanan.appendRow([
      'Periode', 'Gaji_Pokok', 'Total_Tunjangan', 'Porsi_Disiplin_40', 
      'Porsi_Kinerja_60', 'Hari_Tanpa_Laporan', 'Total_Potongan_Disiplin', 'Total_Potongan_Kinerja', 'Potongan_BPJS', 'Gaji_Bersih'
    ]);
    sheetBulanan.getRange("1:1").setFontWeight("bold").setBackground("#FFEA93");
  }

  // Sheet Pengajuan_Khusus
  let sheetKhusus = getSheetSafely(ss, 'Pengajuan_Khusus', ['Pengajuan Khusus', 'pengajuan_khusus']);
  if (!sheetKhusus) {
    sheetKhusus = ss.insertSheet('Pengajuan_Khusus');
    sheetKhusus.appendRow([
      'ID_Pengajuan', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Jenis_Pengajuan', 'Alasan', 'Status', 'Jumlah_Hari'
    ]);
    sheetKhusus.getRange("1:1").setFontWeight("bold").setBackground("#FFEA93");
  }

  return { success: true, message: "Database AbsenKu berhasil dikonfigurasi!" };
}

/**
 * Pengolah Data Mentah Absensi Sebulan (Bulk Processor)
 * Menghitung otomatis durasi kerja, keterlambatan, dan persentase potongan disiplin.
 * Kolom Periode otomatis diturunkan dari kolom Tanggal (bulan & tahun).
 */
function processBulkRawAbsensi(payload) {
  try {
    const ss = getActiveSpreadsheetSafely();
    if (!ss) return { success: false, message: "Spreadsheet aktif tidak ditemukan." };

    let sheetLog = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
    if (!sheetLog) {
      setupDatabase();
      sheetLog = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
    }

    const jamStandardMasuk = payload.jamMasukAcuan || "08:00"; 
    const fallbackPeriode = payload.periode; // Dipakai hanya jika tanggal tidak valid
    const rows = payload.rawEntries; // Array of {tanggal, waktuMasuk, waktuPulang, statusCustom}

    rows.forEach(item => {
      const idAbsen = "ABS-" + Math.floor(Math.random() * 900000 + 100000);
      let status = item.statusCustom || "Hadir";
      let menitTerlambat = 0;
      let pctPotongan = 0;
      let durasiKerja = "0 Jam 0 Menit";

      if (item.waktuMasuk && item.waktuPulang && status !== "Izin" && status !== "Cuti") {
        // Hitung Keterlambatan
        const [hM, mM] = item.waktuMasuk.split(':').map(Number);
        const [hA, mA] = jamStandardMasuk.split(':').map(Number);
        
        const totalMasukSec = hM * 60 + mM;
        const totalAcuanSec = hA * 60 + mA;
        
        if (totalMasukSec > totalAcuanSec) {
          menitTerlambat = totalMasukSec - totalAcuanSec;
          status = "Terlambat";
        }

        // Hitung Potongan Disiplin (40% Tunjangan)
        if (menitTerlambat >= 1 && menitTerlambat <= 30) pctPotongan = 0.5;
        else if (menitTerlambat >= 31 && menitTerlambat <= 60) pctPotongan = 1.0;
        else if (menitTerlambat >= 61 && menitTerlambat <= 90) pctPotongan = 1.25;
        else if (menitTerlambat >= 91) pctPotongan = 1.5;

        // Hitung Durasi Kerja
        const [hP, mP] = item.waktuPulang.split(':').map(Number);
        let totalPulangSec = hP * 60 + mP;
        let diffSec = totalPulangSec - totalMasukSec;
        if (diffSec < 0) diffSec = 0;
        
        const durasiH = Math.floor(diffSec / 60);
        const durasiM = diffSec % 60;
        durasiKerja = `${durasiH} Jam ${durasiM} Menit`;
      } else if (status === "Tanpa Keterangan" || !item.waktuMasuk) {
        status = "Tanpa Keterangan";
        menitTerlambat = 91;
        pctPotongan = 1.5;
      }

      // Kolom Periode diturunkan otomatis dari kolom Tanggal (bulan & tahun)
      const rowPeriode = extractPeriode(null, item.tanggal) || fallbackPeriode || '';

      sheetLog.appendRow([
        idAbsen,
        rowPeriode,
        item.tanggal,
        item.waktuMasuk || "-",
        item.waktuPulang || "-",
        durasiKerja,
        status,
        menitTerlambat,
        pctPotongan,
        item.keterangan || "-"
      ]);
    });

    return { success: true, message: `Berhasil mengolah ${rows.length} data absensi!` };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Quick Input Absensi Harian tunggal
 * Kolom Periode diturunkan otomatis dari kolom Tanggal (bulan & tahun).
 */
function recordQuickAbsen(type) {
  try {
    const ss = getActiveSpreadsheetSafely();
    if (!ss) return { success: false, message: "Spreadsheet aktif tidak ditemukan." };

    let sheet = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
    if (!sheet) {
      setupDatabase();
      sheet = getSheetSafely(ss, 'Log_Absensi', ['Log Absensi', 'log_absensi', 'presensi']);
    }

    const tz = Session.getScriptTimeZone() || "GMT+8";
    const now = new Date();
    const dateStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    const timeStr = Utilities.formatDate(now, tz, "HH:mm");
    // Kolom Periode diturunkan otomatis dari kolom Tanggal
    const periodeStr = extractPeriode(null, dateStr) || Utilities.formatDate(now, tz, "yyyy-MM");

    const data = sheet.getDataRange().getValues();
    const dispData = sheet.getDataRange().getDisplayValues();
    let foundIndex = -1;

    for (let i = 1; i < data.length; i++) {
      const rowTgl = formatTanggalCell(data[i][2], dispData[i] ? dispData[i][2] : null);
      if (rowTgl === dateStr) {
        foundIndex = i + 1;
        break;
      }
    }

    if (type === 'IN') {
      if (foundIndex !== -1) {
        return { success: false, message: "Anda sudah mencatat Absen Masuk hari ini!" };
      }
      
      const idAbsen = "ABS-" + Math.floor(Math.random() * 900000 + 100000);
      const jamAcuan = 8 * 60; // 08:00
      const nowMin = now.getHours() * 60 + now.getMinutes();
      let terlambat = 0;
      let pct = 0;
      let status = "Hadir";

      if (nowMin > jamAcuan) {
        terlambat = nowMin - jamAcuan;
        status = "Terlambat";
        if (terlambat <= 30) pct = 0.5;
        else if (terlambat <= 60) pct = 1.0;
        else if (terlambat <= 90) pct = 1.25;
        else pct = 1.5;
      }

      sheet.appendRow([idAbsen, periodeStr, dateStr, timeStr, "-", "0 Jam 0 Menit", status, terlambat, pct, "Quick Absen Server"]);
      return { success: true, message: `Absen Masuk Berhasil (${timeStr}). Status: ${status}` };

    } else if (type === 'OUT') {
      if (foundIndex === -1) {
        return { success: false, message: "Anda belum melakukan Absen Masuk hari ini!" };
      }

      const waktuMasukRaw = data[foundIndex - 1][3];
      const waktuMasukDisp = dispData[foundIndex - 1] ? dispData[foundIndex - 1][3] : null;
      const waktuMasukStr = formatWaktuCell(waktuMasukRaw, waktuMasukDisp);
      let durasiStr = "0 Jam 0 Menit";

      if (waktuMasukStr !== "-") {
        const [hM, mM] = waktuMasukStr.split(':').map(Number);
        if (!isNaN(hM) && !isNaN(mM)) {
          const totalMasuk = hM * 60 + mM;
          const totalPulang = now.getHours() * 60 + now.getMinutes();
          const diff = Math.max(0, totalPulang - totalMasuk);
          durasiStr = `${Math.floor(diff / 60)} Jam ${diff % 60} Menit`;
        }
      }

      sheet.getRange(foundIndex, 5).setValue(timeStr);
      sheet.getRange(foundIndex, 6).setValue(durasiStr);

      return { success: true, message: `Absen Pulang Berhasil (${timeStr}).` };
    }
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Ambil Dashboard & Rekap Data Berdasarkan Periode
 * Membaca dari spreadsheet aktif dengan normalisasi data dan kalkulasi akurat
 */
function getDashboardData(periode) {
  try {
    const ss = getActiveSpreadsheetSafely();
    if (!ss) {
      return { 
        success: false, 
        message: "Spreadsheet aktif tidak terdeteksi. Pastikan script terhubung dengan Google Sheets." 
      };
    }

    let sheetPotongan = getSheetSafely(ss, 'potongan', []);
    let sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan', 'keuangan']);

    if (!sheetBulanan) {
      setupDatabase();
      sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan', 'keuangan']);
    }

    if (!sheetPotongan) {
      return {
        success: true,
        logs: [],
        stats: { hadir: 0, terlambat: 0, izin: 0, cuti: 0, totalHariAbsensi: 0, totalHariKerjaBerjalan: 0, rasioHariKerja: 0, totalDurasiKerja: '0 Jam', totalWorkMinutes: 0, totalItemLaporan: 0, totalPctDisiplin: 0, potonganDisiplinRp: 0, gajiBersih: 0 },
        summary: null,
        availablePeriods: []
      };
    }

    // Inisialisasi variabel akumulasi absensi
    const logs = [];
    let totHadir = 0, totTerlambat = 0, totIzin = 0, totCuti = 0, totPotonganPctDisiplin = 0;
    let totWorkMinutes = 0, totDaysWithDuration = 0;
    let totHariKerjaBerjalan = 0;
    let totMasukMinutes = 0, totMasukDays = 0;
    let totPulangMinutes = 0, totPulangDays = 0;

    const targetPeriode = String(periode || '').trim();
    const holidayInfo = getHolidayDatesSet(ss, targetPeriode);
    const liburDates = holidayInfo.liburDates;
    const totHariLibur = holidayInfo.totHariLibur;

    // Load Pengajuan Khusus yang berlaku
    const pengajuanList = [];
    let totHariTanpaLaporanPengajuan = 0;
    let sheetKhusus = getSheetSafely(ss, 'Pengajuan_Khusus', ['Pengajuan Khusus', 'pengajuan_khusus']);
    if (sheetKhusus) {
      const kData = sheetKhusus.getDataRange().getValues();
      const kDisp = sheetKhusus.getDataRange().getDisplayValues();
      if (kData.length > 1) {
        const kHeaders = kData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
        let kColMulai = kHeaders.findIndex(h => h.includes('mulai') || h.includes('start'));
        let kColSelesai = kHeaders.findIndex(h => h.includes('selesai') || h.includes('end'));
        let kColTgl = kHeaders.findIndex(h => h.includes('tanggal') || h.includes('tgl'));
        let kColJenis = kHeaders.findIndex(h => h.includes('jenis'));
        let kColAlasan = kHeaders.findIndex(h => h.includes('alasan') || h.includes('ket'));
        let kColStatus = kHeaders.findIndex(h => h.includes('status'));
        let kColJumlahHari = kHeaders.findIndex(h => h.includes('jumlahhari') || (h.includes('hari') && !h.includes('mulai') && !h.includes('selesai')));

        if (kColMulai === -1) kColMulai = kColTgl !== -1 ? kColTgl : 1;
        if (kColSelesai === -1) kColSelesai = kColMulai;
        if (kColJenis === -1) kColJenis = 3;
        if (kColAlasan === -1) kColAlasan = 4;
        if (kColStatus === -1) kColStatus = 5;

        for (let j = 1; j < kData.length; j++) {
          const kRow = kData[j];
          const kDispRow = kDisp[j] || [];
          const statusK = String(kRow[kColStatus] || kDispRow[kColStatus] || '').trim().toLowerCase();
          if (statusK.includes('tolak')) continue;

          const tMulai = formatTanggalCell(kRow[kColMulai], kDispRow[kColMulai]);
          const tSelesai = formatTanggalCell(kRow[kColSelesai], kDispRow[kColSelesai]);
          const jenisK = String(kRow[kColJenis] || kDispRow[kColJenis] || '').trim();
          const alasanK = String(kRow[kColAlasan] || kDispRow[kColAlasan] || '').trim();
          let jmlHariK = kColJumlahHari !== -1 ? parseNumberSafe(kRow[kColJumlahHari]) : 0;

          if (tMulai !== '-') {
            pengajuanList.push({
              mulai: tMulai,
              selesai: tSelesai !== '-' ? tSelesai : tMulai,
              jenis: jenisK,
              alasan: alasanK,
              jumlahHari: jmlHariK
            });

            // Akumulasi Hari Tidak Isi Laporan untuk periode terpilih
            const jenisClean = jenisK.toLowerCase().replace(/[\s_]+/g, '');
            if (jenisClean.includes('tidakisilaporan')) {
              const rangeDates = getDatesInRange(tMulai, tSelesai !== '-' ? tSelesai : tMulai, liburDates);
              const targetPeriodClean = String(periode || '').trim();
              if (targetPeriodClean) {
                const datesInMonth = rangeDates.filter(d => extractPeriode(d, null) === targetPeriodClean);
                if (datesInMonth.length > 0) {
                  if (jmlHariK > 0 && datesInMonth.length === rangeDates.length) {
                    totHariTanpaLaporanPengajuan += jmlHariK;
                  } else {
                    totHariTanpaLaporanPengajuan += datesInMonth.length;
                  }
                }
              } else {
                totHariTanpaLaporanPengajuan += jmlHariK > 0 ? jmlHariK : rangeDates.length;
              }
            }
          }
        }
      }
    }

    const availablePeriods = {};
    const loggedDates = new Set();

    function parseMonthPeriodeFromCell(val, dispVal, fallbackYear) {
      const tz = Session.getScriptTimeZone() || "GMT+8";
      if (val instanceof Date && !isNaN(val.getTime())) {
        return Utilities.formatDate(val, tz, "yyyy-MM");
      }
      const raw = String(dispVal || val || '').trim();
      if (!raw) return '';

      const extracted = extractPeriode(raw, null);
      if (extracted) return extracted;

      const monthMap = {
        januari: 1, jan: 1, january: 1,
        februari: 2, feb: 2, pebruari: 2, february: 2,
        maret: 3, mar: 3, march: 3,
        april: 4, apr: 4,
        mei: 5, may: 5,
        juni: 6, jun: 6, june: 6,
        juli: 7, jul: 7, july: 7,
        agustus: 8, agu: 8, agt: 8, agust: 8, aug: 8, august: 8,
        september: 9, sep: 9, sept: 9,
        oktober: 10, okt: 10, oct: 10, october: 10,
        november: 11, nov: 11, nop: 11, nopember: 11,
        desember: 12, des: 12, dec: 12, december: 12
      };

      const lower = raw.toLowerCase();
      const yearMatch = lower.match(/\b(20\d{2})\b/);
      const year = yearMatch ? yearMatch[1] : fallbackYear;

      if (/^\d{1,2}$/.test(lower)) {
        const mNum = parseInt(lower, 10);
        if (mNum >= 1 && mNum <= 12) {
          return year + '-' + String(mNum).padStart(2, '0');
        }
      }

      const tokens = lower.replace(/[^a-z\s]/g, ' ').trim().split(/\s+/);
      for (let t = 0; t < tokens.length; t++) {
        if (monthMap[tokens[t]]) {
          return year + '-' + String(monthMap[tokens[t]]).padStart(2, '0');
        }
      }
      return '';
    }

    const targetYearMatch = targetPeriode.match(/^(\d{4})-/);
    const fallbackYear = targetYearMatch
      ? targetYearMatch[1]
      : Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "GMT+8", "yyyy");

    // Tarik nama bulan (G32:G43) dan matriks absensi harian (H32:AD43) dari sheet "potongan"
    const bulanDisp = sheetPotongan.getRange('G32:G43').getDisplayValues();
    const bulanRaw = sheetPotongan.getRange('G32:G43').getValues();
    const absensiDisp = sheetPotongan.getRange('H32:AD43').getDisplayValues();
    const absensiRaw = sheetPotongan.getRange('H32:AD43').getValues();

    for (let r = 0; r < bulanDisp.length; r++) {
      const rowPeriode = parseMonthPeriodeFromCell(bulanRaw[r][0], bulanDisp[r][0], fallbackYear);
      if (!rowPeriode) continue;

      availablePeriods[rowPeriode] = true;

      const matchesPeriod = !targetPeriode || rowPeriode === targetPeriode;
      if (!matchesPeriod) continue;

      const workingDates = getWorkingDatesForMonth(rowPeriode, liburDates);
      const tzNow = Session.getScriptTimeZone() || "GMT+8";
      const todayStr = Utilities.formatDate(new Date(), tzNow, "yyyy-MM-dd");
      totHariKerjaBerjalan += workingDates.filter(d => d <= todayStr).length;
      const rowAbsensiDisp = absensiDisp[r] || [];
      const rowAbsensiRaw = absensiRaw[r] || [];

      for (let c = 0; c < rowAbsensiDisp.length; c++) {
        if (c >= workingDates.length) break;
        const cellDisp = String(rowAbsensiDisp[c] || '').trim();
        const cellVal = rowAbsensiRaw[c];
        const cellText = cellDisp || (cellVal !== null && cellVal !== undefined ? String(cellVal).trim() : '');
        if (!cellText) continue;

        // Pisahkan nilai sel berdasarkan karakter spasi menjadi jam pagi (masuk) dan sore (pulang)
        const parts = cellText.split(/\s+/);
        const firstPart = parts[0] || '';
        const secondPart = parts[1] || '';

        const isTimeLike = (str) => /^\d{1,2}:\d{2}(:\d{2})?$/.test(str);
        let rawMasuk = '';
        let rawPulang = '';
        let statusRaw = '';

        if (isTimeLike(firstPart) || firstPart === '-') {
          rawMasuk = firstPart === '-' ? '' : firstPart;
          if (secondPart && (isTimeLike(secondPart) || secondPart === '-')) {
            rawPulang = secondPart === '-' ? '' : secondPart;
          }
        } else {
          statusRaw = cellText;
        }

        const tanggalFormatted = workingDates[c];
        const isHariLibur = liburDates.has(tanggalFormatted);
        if (!isHariLibur) {
          loggedDates.add(tanggalFormatted);
        }

        const masukFormatted = rawMasuk ? formatWaktuCell(rawMasuk, rawMasuk) : '-';
        const pulangFormatted = rawPulang ? formatWaktuCell(rawPulang, rawPulang) : '-';
        const statusLower = statusRaw.toLowerCase();

        // Cek apakah tanggal ini berada dalam range Pengajuan Khusus aktif
        let matchPengajuan = null;
        for (let k = 0; k < pengajuanList.length; k++) {
          const p = pengajuanList[k];
          if (tanggalFormatted >= p.mulai && tanggalFormatted <= p.selesai) {
            matchPengajuan = p;
            break;
          }
        }

        const isPengajuanCuti = matchPengajuan && matchPengajuan.jenis === 'Cuti';
        const isPengajuanDinas = matchPengajuan && matchPengajuan.jenis === 'Dinas Luar';

        // Parse menit terlambat & persentase potongan disiplin
        let menitTerlambat = 0;
        let pctDisiplin = 0;

        const hasMasuk = masukFormatted !== '-' && masukFormatted !== '';
        
        // Auto-detect menit terlambat jika acuan 08:00
        if (menitTerlambat === 0 && hasMasuk && !isHariLibur && !statusLower.includes('izin') && !statusLower.includes('cuti') && !statusLower.includes('dinas') && !isPengajuanCuti && !isPengajuanDinas) {
          const timeParts = masukFormatted.split(':').map(Number);
          if (timeParts.length >= 2 && !isNaN(timeParts[0]) && !isNaN(timeParts[1])) {
            const totalMasukSec = timeParts[0] * 60 + timeParts[1];
            const totalAcuanSec = 8 * 60; // 08:00
            if (totalMasukSec > totalAcuanSec) {
              menitTerlambat = totalMasukSec - totalAcuanSec;
            }
          }
        }

        // Tentukan status kehadiran dan terapkan aturan pengecualian
        let finalStatus = statusRaw;
        let ketFormatted = '-';

        if (isHariLibur && !hasMasuk) {
          finalStatus = "Hari Libur";
          menitTerlambat = 0;
          pctDisiplin = 0;
          ketFormatted = "Hari Libur";
        } else if (isPengajuanCuti) {
          // CUTI: Membebaskan/mengecualikan absen masuk dan absen pulang dari perhitungan disiplin
          finalStatus = "Cuti";
          menitTerlambat = 0;
          pctDisiplin = 0;
          if (ketFormatted === '-' && matchPengajuan.alasan) {
            ketFormatted = 'Cuti: ' + matchPengajuan.alasan;
          }
        } else if (isPengajuanDinas) {
          // DINAS LUAR: Membebaskan/mengecualikan absen pulang dari perhitungan disiplin
          if (!hasMasuk) {
            finalStatus = "Dinas Luar";
            menitTerlambat = 0;
            pctDisiplin = 0;
          } else {
            // Jika ada absen masuk, hanya terlambat masuk yang dihitung; absen pulang dibebaskan
            if (menitTerlambat > 0) {
              finalStatus = "Terlambat";
              if (pctDisiplin === 0) {
                if (menitTerlambat >= 1 && menitTerlambat <= 30) pctDisiplin = 0.5;
                else if (menitTerlambat >= 31 && menitTerlambat <= 60) pctDisiplin = 1.0;
                else if (menitTerlambat >= 61 && menitTerlambat <= 90) pctDisiplin = 1.25;
                else if (menitTerlambat >= 91) pctDisiplin = 1.5;
              }
            } else {
              finalStatus = "Dinas Luar";
              pctDisiplin = 0;
            }
          }
          if (ketFormatted === '-' && matchPengajuan.alasan) {
            ketFormatted = 'Dinas Luar: ' + matchPengajuan.alasan;
          }
        } else {
          // Status regular & Sanggahan (mengikuti logic existing)
          const isDinasLuar = statusLower.includes('dinas');
          const isLate = !isDinasLuar && (statusLower.includes('terlambat') || menitTerlambat > 0);
          const isIzin = statusLower.includes('izin');
          const isCuti = statusLower.includes('cuti');
          const isAlpa = statusLower.includes('tanpa keterangan') || statusLower.includes('alpa') || statusLower === 'tk' || (!hasMasuk && !isIzin && !isCuti && !isDinasLuar && !statusLower.includes('hadir'));

          if (isLate) {
            finalStatus = "Terlambat";
          } else if (isDinasLuar) {
            finalStatus = "Dinas Luar";
          } else if (isIzin) {
            finalStatus = "Izin";
          } else if (isCuti) {
            finalStatus = "Cuti";
          } else if (isAlpa) {
            finalStatus = "Tanpa Keterangan";
          } else if (hasMasuk || statusLower.includes('hadir')) {
            finalStatus = "Hadir";
          } else if (!finalStatus) {
            finalStatus = "Hadir";
          }

          // Auto-calculate persen potongan disiplin berdasarkan formula jika 0
          if (pctDisiplin === 0) {
            if (menitTerlambat >= 1 && menitTerlambat <= 30) pctDisiplin = 0.5;
            else if (menitTerlambat >= 31 && menitTerlambat <= 60) pctDisiplin = 1.0;
            else if (menitTerlambat >= 61 && menitTerlambat <= 90) pctDisiplin = 1.25;
            else if (menitTerlambat >= 91) pctDisiplin = 1.5;
            else if (isAlpa) pctDisiplin = 1.5;
          }
        }

        // Hitung durasi kerja
        let durasiFormatted = '';
        let currentWorkMin = 0;
        if (hasMasuk && pulangFormatted !== '-' && pulangFormatted !== '') {
          const [hM, mM] = masukFormatted.split(':').map(Number);
          const [hP, mP] = pulangFormatted.split(':').map(Number);
          if (!isNaN(hM) && !isNaN(mM) && !isNaN(hP) && !isNaN(mP)) {
            const totalMasukSec = hM * 60 + mM;
            const totalPulangSec = hP * 60 + mP;
            const diffSec = Math.max(0, totalPulangSec - totalMasukSec);
            currentWorkMin = diffSec;
            durasiFormatted = `${Math.floor(diffSec / 60)} Jam ${diffSec % 60} Menit`;
          }
        }
        if (currentWorkMin > 0) {
          totWorkMinutes += currentWorkMin;
          totDaysWithDuration++;
        }

        // Akumulasi jam masuk & jam pulang untuk rata-rata
        if (hasMasuk) {
          const masukParts = masukFormatted.split(':').map(Number);
          if (masukParts.length >= 2 && !isNaN(masukParts[0]) && !isNaN(masukParts[1])) {
            totMasukMinutes += masukParts[0] * 60 + masukParts[1];
            totMasukDays++;
          }
        }
        if (pulangFormatted !== '-' && pulangFormatted !== '') {
          const pulangParts = pulangFormatted.split(':').map(Number);
          if (pulangParts.length >= 2 && !isNaN(pulangParts[0]) && !isNaN(pulangParts[1])) {
            totPulangMinutes += pulangParts[0] * 60 + pulangParts[1];
            totPulangDays++;
          }
        }
        if (!durasiFormatted) {
          durasiFormatted = (finalStatus === 'Cuti' ? 'Cuti' : (finalStatus === 'Dinas Luar' ? 'Dinas Luar' : '-'));
        }

        logs.push({
          id: `ABS-${rowPeriode.replace('-', '')}-${String(c + 1).padStart(2, '0')}`,
          periode: rowPeriode || targetPeriode,
          tanggal: tanggalFormatted,
          masuk: masukFormatted,
          pulang: pulangFormatted,
          durasi: durasiFormatted,
          status: finalStatus,
          terlambat: menitTerlambat,
          pctDisiplin: pctDisiplin,
          keterangan: ketFormatted
        });

        // Rekap KPI
        if (finalStatus === 'Hadir' || finalStatus === 'Terlambat' || finalStatus === 'Dinas Luar' || hasMasuk) {
          totHadir++;
        }
        if (finalStatus === 'Terlambat' || menitTerlambat > 0) {
          totTerlambat++;
        }
        if (finalStatus === 'Izin') totIzin++;
        if (finalStatus === 'Cuti') totCuti++;

        totPotonganPctDisiplin += pctDisiplin;
      }
    }

    // Tambahkan tanggal dalam range pengajuan Cuti & Dinas Luar yang belum tercatat di Log_Absensi
    const targetPeriodeClean = String(periode || '').trim();
    if (targetPeriodeClean) {
      pengajuanList.forEach(p => {
        if (p.jenis === 'Cuti' || p.jenis === 'Dinas Luar') {
          const rangeDates = getDatesInRange(p.mulai, p.selesai, liburDates);
          rangeDates.forEach(dStr => {
            const dPeriod = extractPeriode(dStr, null);
            if (dPeriod === targetPeriodeClean && !loggedDates.has(dStr) && !liburDates.has(dStr)) {
              loggedDates.add(dStr);
              if (p.jenis === 'Cuti') {
                logs.push({
                  id: 'CUTI-' + dStr.replace(/-/g, ''),
                  periode: targetPeriodeClean,
                  tanggal: dStr,
                  masuk: '-',
                  pulang: '-',
                  durasi: 'Cuti',
                  status: 'Cuti',
                  terlambat: 0,
                  pctDisiplin: 0,
                  keterangan: p.alasan ? 'Cuti: ' + p.alasan : '-'
                });
                totCuti++;
              } else if (p.jenis === 'Dinas Luar') {
                logs.push({
                  id: 'DL-' + dStr.replace(/-/g, ''),
                  periode: targetPeriodeClean,
                  tanggal: dStr,
                  masuk: '-',
                  pulang: '-',
                  durasi: 'Dinas Luar',
                  status: 'Dinas Luar',
                  terlambat: 0,
                  pctDisiplin: 0,
                  keterangan: p.alasan ? 'Dinas Luar: ' + p.alasan : '-'
                });
                totHadir++;
              }
            }
          });
        }
      });
      // Sort logs by tanggal
      logs.sort((a, b) => String(a.tanggal).localeCompare(String(b.tanggal)));
    }

    // Load Data Bulanan & Hitung Keuangan Berdasarkan Bulan Terpilih (Pick Month)
    let summary = null;
    let fallbackGajiPokok = 0;
    let fallbackTotalTunjangan = 0;
    let fallbackPotonganBpjs = 0;

    const targetPeriodeFilter = String(periode || '').trim();

    if (sheetBulanan) {
      const bulananData = sheetBulanan.getDataRange().getValues();
      let bColGaji = 1, bColTunj = 2, bColDisiplin = 3, bColKinerja = 4, bColHari = 5;
      let bColPotDis = 6, bColPotKin = 7, bColBpjs = -1, bColGajiBersih = 8;

      if (bulananData.length > 0) {
        const bHeaders = bulananData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
        const idxG = bHeaders.findIndex(h => h.includes('pokok'));
        const idxT = bHeaders.findIndex(h => h.includes('tunjangan') || h.includes('tpp'));
        const idxD = bHeaders.findIndex(h => h.includes('porsidisiplin') || (h.includes('disiplin') && !h.includes('potongan')));
        const idxK = bHeaders.findIndex(h => h.includes('porsikinerja') || (h.includes('kinerja') && !h.includes('potongan') && !h.includes('laporan')));
        const idxH = bHeaders.findIndex(h => h.includes('hari') || h.includes('laporan'));
        const idxPD = bHeaders.findIndex(h => h.includes('potongan') && (h.includes('disiplin') || h.includes('tpp')));
        const idxPK = bHeaders.findIndex(h => h.includes('potongan') && h.includes('kinerja'));
        const idxBP = bHeaders.findIndex(h => h.includes('bpjs'));
        const idxGB = bHeaders.findIndex(h => h.includes('bersih') || h.includes('net'));

        if (idxG !== -1) bColGaji = idxG;
        if (idxT !== -1) bColTunj = idxT;
        if (idxD !== -1) bColDisiplin = idxD;
        if (idxK !== -1) bColKinerja = idxK;
        if (idxH !== -1) bColHari = idxH;
        else bColHari = 5; // Default Kolom F (0-indexed 5)
        if (idxPD !== -1) bColPotDis = idxPD;
        if (idxPK !== -1) bColPotKin = idxPK;
        if (idxBP !== -1) bColBpjs = idxBP;
        if (idxGB !== -1) bColGajiBersih = idxGB;
      }

      for (let i = 1; i < bulananData.length; i++) {
        const bRow = bulananData[i];
        if (!bRow || bRow.every(c => c === '' || c === null || c === undefined)) continue;

        const bPeriode = extractPeriode(bRow[0], null) || String(bRow[0]).trim();
        const gPokok = parseNumberSafe(bRow[bColGaji]);
        const totTunj = parseNumberSafe(bRow[bColTunj]);
        const potBpjs = bColBpjs !== -1 ? parseNumberSafe(bRow[bColBpjs]) : 0;
        const hTanpaLap = parseNumberSafe(bRow[bColHari]);

        if (gPokok > 0 || totTunj > 0) {
          fallbackGajiPokok = gPokok;
          fallbackTotalTunjangan = totTunj;
          fallbackPotonganBpjs = potBpjs;
        }

        if (targetPeriodeFilter && (bPeriode === targetPeriodeFilter || String(bRow[0]).trim() === targetPeriodeFilter)) {
          summary = {
            periode: targetPeriodeFilter,
            gajiPokok: gPokok,
            totalTunjangan: totTunj,
            porsiDisiplin: parseNumberSafe(bRow[bColDisiplin]),
            porsiKinerja: parseNumberSafe(bRow[bColKinerja]),
            potonganBpjs: potBpjs,
            hariTanpaLaporan: hTanpaLap,
            potonganDisiplinRp: parseNumberSafe(bRow[bColPotDis]),
            potonganKinerjaRp: parseNumberSafe(bRow[bColPotKin]),
            gajiBersih: parseNumberSafe(bRow[bColGajiBersih])
          };
          break;
        }
      }
    }

    // Hitung rata-rata dan total akumulasi durasi kerja
    const avgWorkMin = totDaysWithDuration > 0 ? Math.round(totWorkMinutes / totDaysWithDuration) : 0;
    const avgDurasiHours = Math.floor(avgWorkMin / 60);
    const avgDurasiRemainderMin = avgWorkMin % 60;
    const avgDurasiStr = avgWorkMin > 0 ? `${avgDurasiHours} Jam ${avgDurasiRemainderMin} Menit` : '0 Jam';
    const totalDurasiHours = Math.floor(totWorkMinutes / 60);
    const totalDurasiRemainderMin = totWorkMinutes % 60;
    const totalDurasiStr = totWorkMinutes > 0 ? `${totalDurasiHours} Jam ${totalDurasiRemainderMin} Menit` : '0 Jam';

    // Hitung rata-rata jam masuk & jam pulang
    function minsToHHmm(totalMins) {
      const h = Math.floor(totalMins / 60);
      const m = Math.round(totalMins % 60);
      return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
    }
    const avgMasukStr = totMasukDays > 0 ? minsToHHmm(totMasukMinutes / totMasukDays) : '-';
    const avgPulangStr = totPulangDays > 0 ? minsToHHmm(totPulangMinutes / totPulangDays) : '-';

    // Gunakan TPP Pegawai sebagai dasar perhitungan utama (dari summary atau fallback)
    const tppPegawai = summary ? (summary.tppPegawai || summary.totalTunjangan || summary.gajiPokok || 0) : (fallbackTotalTunjangan || fallbackGajiPokok || 0);
    const potonganBpjs = summary ? summary.potonganBpjs : fallbackPotonganBpjs;
    // Sumber perhitungan Pot. Kinerja (60%): Gunakan data Pengajuan Khusus (Tidak Isi Laporan)
    let hariTanpaLaporan = totHariTanpaLaporanPengajuan;
    if (hariTanpaLaporan === 0 && summary && summary.hariTanpaLaporan > 0) {
      hariTanpaLaporan = summary.hariTanpaLaporan;
    }

    // Total Hari Absensi bulan terpilih dari log kehadiran aktual (dikecualikan hari libur dari E46:E80)
    let effectiveLoggedCount = 0;
    loggedDates.forEach(d => {
      if (!liburDates.has(d)) effectiveLoggedCount++;
    });
    const totalHariAbsensi = effectiveLoggedCount > 0 ? effectiveLoggedCount : logs.filter(l => l.status !== 'Hari Libur').length;
    const rasioHariKerja = totHariKerjaBerjalan > 0 ? Math.round((totalHariAbsensi / totHariKerjaBerjalan) * 1000) / 10 : 0;
    const totalItemLaporan = totalHariAbsensi * 2;

    // Porsi Disiplin (40%) & Porsi Kinerja (60%) dari TPP Pegawai
    const porsiDisiplin = tppPegawai * 0.40;
    const porsiKinerja = tppPegawai * 0.60;

    // 1. Potongan Disiplin (40% TPP)
    const pctDisiplinCapped = Math.min(100, Math.max(0, totPotonganPctDisiplin));
    const nominalPotonganDisiplin = Math.round(porsiDisiplin * (pctDisiplinCapped / 100));

    // 2. Potongan Kinerja (60% TPP): Formula Hari Tanpa Laporan ÷ Total Hari Absensi bulan terpilih × 100%
    const pctKinerja = totalHariAbsensi > 0 ? (hariTanpaLaporan / totalHariAbsensi) * 100 : 0;
    const pctKinerjaCapped = Math.min(100, Math.max(0, pctKinerja));
    const nominalPotonganKinerja = Math.round(porsiKinerja * (pctKinerjaCapped / 100));

    // Nilai Potongan Kinerja & Disiplin per hari (persentase dan nominal Rp) untuk tabel log presensi harian
    const dailyPctKinerja = totalHariAbsensi > 0 ? Number((pctKinerjaCapped / totalHariAbsensi).toFixed(2)) : 0;
    logs.forEach(l => {
      l.pctKinerja = dailyPctKinerja;
      l.potonganDisiplinRp = Math.round(porsiDisiplin * (Number(l.pctDisiplin || 0) / 100));
      l.potonganKinerjaRp = Math.round(porsiKinerja * (dailyPctKinerja / 100));
    });

    // 3. Total Potongan TPP (Pot. Disiplin + Pot. Kinerja)
    const nominalPotonganTPP = nominalPotonganDisiplin + nominalPotonganKinerja;
    const pctPotonganTPP = tppPegawai > 0 ? (nominalPotonganTPP / tppPegawai) * 100 : 0;

    // 4. Estimasi Gaji / TPP Bersih
    const gajiBersih = tppPegawai - (nominalPotonganTPP + potonganBpjs);

    const calculatedSummary = {
      periode: targetPeriodeFilter,
      tppPegawai: tppPegawai,
      totalTunjangan: tppPegawai,
      gajiPokok: tppPegawai,
      porsiDisiplin: porsiDisiplin,
      porsiKinerja: porsiKinerja,
      potonganBpjs: potonganBpjs,
      hariTanpaLaporan: hariTanpaLaporan,
      hariLibur: totHariLibur,
      totalHariAbsensi: totalHariAbsensi,
      totalHariKerjaBerjalan: totHariKerjaBerjalan,
      rasioHariKerja: rasioHariKerja,
      totalDurasiKerja: totalDurasiStr,
      totalWorkMinutes: totWorkMinutes,
      totalItemLaporan: totalItemLaporan,
      avgDurasiKerja: avgDurasiStr,
      avgDurasiHours: avgDurasiHours,
      avgDurasiMinutes: avgDurasiRemainderMin,
      avgJamMasuk: avgMasukStr,
      avgJamPulang: avgPulangStr,
      pctDisiplin: Math.round(pctDisiplinCapped * 100) / 100,
      pctKinerja: Math.round(pctKinerjaCapped * 100) / 100,
      dailyPctKinerja: dailyPctKinerja,
      pctPotonganTPP: Math.round(pctPotonganTPP * 100) / 100,
      potonganDisiplinRp: nominalPotonganDisiplin,
      potonganKinerjaRp: nominalPotonganKinerja,
      potonganTppRp: nominalPotonganTPP,
      gajiBersih: gajiBersih,
      isConfigured: (tppPegawai > 0)
    };

    return {
      success: true,
      logs: logs,
      stats: {
        hadir: totHadir,
        terlambat: totTerlambat,
        izin: totIzin,
        cuti: totCuti,
        hariLibur: totHariLibur,
        totalHariAbsensi: totalHariAbsensi,
        totalHariKerjaBerjalan: totHariKerjaBerjalan,
        rasioHariKerja: rasioHariKerja,
        totalDurasiKerja: totalDurasiStr,
        totalWorkMinutes: totWorkMinutes,
        totalItemLaporan: totalItemLaporan,
        avgDurasiKerja: avgDurasiStr,
        avgDurasiHours: avgDurasiHours,
        avgDurasiMinutes: avgDurasiRemainderMin,
        avgJamMasuk: avgMasukStr,
        avgJamPulang: avgPulangStr,
        totalPctDisiplin: Math.round(pctDisiplinCapped * 100) / 100,
        pctKinerja: Math.round(pctKinerjaCapped * 100) / 100,
        dailyPctKinerja: dailyPctKinerja,
        pctPotonganTPP: Math.round(pctPotonganTPP * 100) / 100,
        potonganDisiplinRp: nominalPotonganDisiplin,
        potonganKinerjaRp: nominalPotonganKinerja,
        potonganTppRp: nominalPotonganTPP,
        gajiBersih: gajiBersih
      },
      summary: calculatedSummary,
      availablePeriods: Object.keys(availablePeriods)
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Helper: Menghitung total hari tidak isi laporan dari sheet Pengajuan_Khusus untuk periode YYYY-MM
 */
function countHariTanpaLaporanFromPengajuan(ss, periode) {
  let sheetKhusus = getSheetSafely(ss, 'Pengajuan_Khusus', ['Pengajuan Khusus', 'pengajuan_khusus']);
  if (!sheetKhusus) return 0;

  const kData = sheetKhusus.getDataRange().getValues();
  const kDisp = sheetKhusus.getDataRange().getDisplayValues();
  if (kData.length <= 1) return 0;

  const kHeaders = kData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
  let kColMulai = kHeaders.findIndex(h => h.includes('mulai') || h.includes('start'));
  let kColSelesai = kHeaders.findIndex(h => h.includes('selesai') || h.includes('end'));
  let kColTgl = kHeaders.findIndex(h => h.includes('tanggal') || h.includes('tgl'));
  let kColJenis = kHeaders.findIndex(h => h.includes('jenis'));
  let kColStatus = kHeaders.findIndex(h => h.includes('status'));
  let kColJumlahHari = kHeaders.findIndex(h => h.includes('jumlahhari') || (h.includes('hari') && !h.includes('mulai') && !h.includes('selesai')));

  if (kColMulai === -1) kColMulai = kColTgl !== -1 ? kColTgl : 1;
  if (kColSelesai === -1) kColSelesai = kColMulai;
  if (kColJenis === -1) kColJenis = 3;
  if (kColStatus === -1) kColStatus = 5;

  let totalHari = 0;
  const targetPeriod = String(periode || '').trim();
  const liburDates = getHolidayDatesSet(ss, targetPeriod).liburDates;

  for (let j = 1; j < kData.length; j++) {
    const kRow = kData[j];
    const kDispRow = kDisp[j] || [];
    const statusK = String(kRow[kColStatus] || kDispRow[kColStatus] || '').trim().toLowerCase();
    if (statusK.includes('tolak')) continue;

    const jenisK = String(kRow[kColJenis] || kDispRow[kColJenis] || '').trim().toLowerCase().replace(/[\s_]+/g, '');
    if (!jenisK.includes('tidakisilaporan')) continue;

    const tMulai = formatTanggalCell(kRow[kColMulai], kDispRow[kColMulai]);
    const tSelesai = formatTanggalCell(kRow[kColSelesai], kDispRow[kColSelesai]);
    if (tMulai === '-') continue;

    let jmlHari = kColJumlahHari !== -1 ? parseNumberSafe(kRow[kColJumlahHari]) : 0;
    const finalSelesai = tSelesai !== '-' ? tSelesai : tMulai;
    const rangeDates = getDatesInRange(tMulai, finalSelesai, liburDates);

    if (targetPeriod) {
      const datesInMonth = rangeDates.filter(d => extractPeriode(d, null) === targetPeriod);
      if (datesInMonth.length > 0) {
        if (jmlHari > 0 && datesInMonth.length === rangeDates.length) {
          totalHari += jmlHari;
        } else {
          totalHari += datesInMonth.length;
        }
      }
    } else {
      totalHari += jmlHari > 0 ? jmlHari : rangeDates.length;
    }
  }

  return totalHari;
}

/**
 * Helper: Sinkronkan Hari_Tanpa_Laporan ke Data_Bulanan dari sheet Pengajuan_Khusus
 */
function updateDataBulananFromPengajuan(ss, periode) {
  try {
    let sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan', 'keuangan']);
    if (!sheetBulanan) return;

    const bData = sheetBulanan.getDataRange().getValues();
    if (bData.length <= 1) return;

    let bColHari = 5;
    let bColGaji = 1, bColTunj = 2, bColPotDis = 6, bColPotKin = 7, bColBpjs = -1, bColGajiBersih = 8;

    const bHeaders = bData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
    const idxH = bHeaders.findIndex(h => h.includes('hari') || h.includes('laporan'));
    if (idxH !== -1) bColHari = idxH;
    const idxG = bHeaders.findIndex(h => h.includes('pokok'));
    if (idxG !== -1) bColGaji = idxG;
    const idxT = bHeaders.findIndex(h => h.includes('tunjangan') || h.includes('tpp'));
    if (idxT !== -1) bColTunj = idxT;
    const idxPD = bHeaders.findIndex(h => h.includes('potongan') && (h.includes('disiplin') || h.includes('tpp')));
    if (idxPD !== -1) bColPotDis = idxPD;
    const idxPK = bHeaders.findIndex(h => h.includes('potongan') && h.includes('kinerja'));
    if (idxPK !== -1) bColPotKin = idxPK;
    const idxBP = bHeaders.findIndex(h => h.includes('bpjs'));
    if (idxBP !== -1) bColBpjs = idxBP;
    const idxGB = bHeaders.findIndex(h => h.includes('bersih') || h.includes('net'));
    if (idxGB !== -1) bColGajiBersih = idxGB;

    const totHari = countHariTanpaLaporanFromPengajuan(ss, periode);

    for (let i = 1; i < bData.length; i++) {
      const bPeriode = extractPeriode(bData[i][0], null) || String(bData[i][0]).trim();
      if (bPeriode === periode) {
        sheetBulanan.getRange(i + 1, bColHari + 1).setValue(totHari);

        // Recalculate Potongan Kinerja & Gaji Bersih di baris tersebut
        const tppVal = parseNumberSafe(bData[i][bColTunj] || bData[i][bColGaji]);
        if (tppVal > 0) {
          const porsiKinerja = tppVal * 0.60;
          const dashData = getDashboardData(periode);
          const totalHariAbsensi = (dashData.stats && dashData.stats.totalHariAbsensi) ? dashData.stats.totalHariAbsensi : 1;
          const pctKin = totalHariAbsensi > 0 ? (totHari / totalHariAbsensi) * 100 : 0;
          const nomPotKin = Math.round(porsiKinerja * (Math.min(100, pctKin) / 100));
          if (bColPotKin !== -1) sheetBulanan.getRange(i + 1, bColPotKin + 1).setValue(nomPotKin);

          const nomPotDis = bColPotDis !== -1 ? parseNumberSafe(bData[i][bColPotDis]) : 0;
          const potBpjs = bColBpjs !== -1 ? parseNumberSafe(bData[i][bColBpjs]) : 0;
          const gajiBersih = tppVal - (nomPotDis + nomPotKin + potBpjs);
          if (bColGajiBersih !== -1) sheetBulanan.getRange(i + 1, bColGajiBersih + 1).setValue(gajiBersih);
        }
        break;
      }
    }
  } catch (err) {
    console.warn("Gagal update data bulanan dari pengajuan: " + err.message);
  }
}

/**
 * Simpan Data Parameter Keuangan Bulanan (TPP & BPJS)
 * Menjaga integritas hariTanpaLaporan dari Pengajuan Khusus
 */
function saveMonthlyParameters(payload) {
  try {
    const ss = getActiveSpreadsheetSafely();
    if (!ss) return { success: false, message: "Spreadsheet aktif tidak ditemukan." };

    let sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan', 'keuangan']);
    if (!sheetBulanan) {
      setupDatabase();
      sheetBulanan = getSheetSafely(ss, 'Data_Bulanan', ['Data Bulanan', 'data_bulanan', 'bulanan', 'keuangan']);
    }

    const data = sheetBulanan.getDataRange().getValues();
    let foundIndex = -1;

    for (let i = 1; i < data.length; i++) {
      const p = extractPeriode(data[i][0], null) || String(data[i][0]).trim();
      if (p === payload.periode || String(data[i][0]).trim() === payload.periode) {
        foundIndex = i + 1;
        break;
      }
    }

    const tppPegawai = parseNumberSafe(payload.tppPegawai || payload.totalTunjangan || payload.gajiPokok);
    const gajiPokok = tppPegawai;
    const totalTunjangan = tppPegawai;
    const potonganBpjs = parseNumberSafe(payload.potonganBpjs);

    // Ambil Hari_Tanpa_Laporan dari Pengajuan Khusus atau pertahankan data existing jika payload tidak menyertakan
    let hariTanpaLaporan = parseNumberSafe(payload.hariTanpaLaporan);
    if (hariTanpaLaporan <= 0) {
      const hariFromPengajuan = countHariTanpaLaporanFromPengajuan(ss, payload.periode);
      if (hariFromPengajuan > 0) {
        hariTanpaLaporan = hariFromPengajuan;
      } else if (foundIndex !== -1 && data[foundIndex - 1]) {
        let colHari = 5;
        if (data.length > 0) {
          const headers = data[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
          const idxH = headers.findIndex(h => h.includes('hari') || h.includes('laporan'));
          if (idxH !== -1) colHari = idxH;
        }
        hariTanpaLaporan = parseNumberSafe(data[foundIndex - 1][colHari]);
      }
    }

    const porsiDisiplin = tppPegawai * 0.40;
    const porsiKinerja = tppPegawai * 0.60;

    // Hitung Potongan Disiplin & Total Hari Absensi dari log absensi aktual bulan terpilih
    const dashData = getDashboardData(payload.periode);
    const totalPctDisiplin = (dashData.stats && dashData.stats.totalPctDisiplin) ? dashData.stats.totalPctDisiplin : 0;
    const pctDisiplinCapped = Math.min(100, Math.max(0, totalPctDisiplin));
    const nominalPotonganDisiplin = Math.round(porsiDisiplin * (pctDisiplinCapped / 100));

    // Hitung Potongan Kinerja (60%): Hari Tanpa Laporan ÷ Total Hari Absensi bulan terpilih × 100%
    const totalHariAbsensi = (dashData.stats && dashData.stats.totalHariAbsensi !== undefined) 
      ? dashData.stats.totalHariAbsensi 
      : ((dashData.logs && dashData.logs.length) ? dashData.logs.length : 0);
    const pctKinerja = totalHariAbsensi > 0 ? (hariTanpaLaporan / totalHariAbsensi) * 100 : 0;
    const pctKinerjaCapped = Math.min(100, Math.max(0, pctKinerja));
    const nominalPotonganKinerja = Math.round(porsiKinerja * (pctKinerjaCapped / 100));

    // Total Potongan TPP (Disiplin + Kinerja)
    const nominalPotonganTPP = nominalPotonganDisiplin + nominalPotonganKinerja;
    const gajiBersih = tppPegawai - (nominalPotonganTPP + potonganBpjs);

    // Cek header untuk posisi kolom BPJS
    let bpjsColIdx = -1;
    if (data.length > 0) {
      const headers = data[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
      bpjsColIdx = headers.findIndex(h => h.includes('bpjs'));
    }

    if (bpjsColIdx === -1 && data.length > 0) {
      const lastCol = sheetBulanan.getLastColumn();
      sheetBulanan.getRange(1, lastCol + 1).setValue('Potongan_BPJS').setFontWeight('bold').setBackground('#FFEA93');
      bpjsColIdx = lastCol;
    }

    let rowValue;
    if (bpjsColIdx === 8) {
      rowValue = [
        payload.periode,
        gajiPokok,
        totalTunjangan,
        porsiDisiplin,
        porsiKinerja,
        hariTanpaLaporan,
        nominalPotonganDisiplin,
        nominalPotonganKinerja,
        potonganBpjs,
        gajiBersih
      ];
    } else if (bpjsColIdx > 8) {
      rowValue = [
        payload.periode,
        gajiPokok,
        totalTunjangan,
        porsiDisiplin,
        porsiKinerja,
        hariTanpaLaporan,
        nominalPotonganDisiplin,
        nominalPotonganKinerja,
        gajiBersih,
        potonganBpjs
      ];
    } else {
      rowValue = [
        payload.periode,
        gajiPokok,
        totalTunjangan,
        porsiDisiplin,
        porsiKinerja,
        hariTanpaLaporan,
        nominalPotonganDisiplin,
        nominalPotonganKinerja,
        potonganBpjs,
        gajiBersih
      ];
    }

    if (foundIndex !== -1) {
      sheetBulanan.getRange(foundIndex, 1, 1, rowValue.length).setValues([rowValue]);
    } else {
      sheetBulanan.appendRow(rowValue);
    }

    return { success: true, message: "Kalkulasi Keuangan Bulanan Berhasil Diperbarui!" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Simpan Pengajuan Khusus (Dinas Luar, Cuti, Sanggahan, Tidak Isi Laporan)
 * Mendukung periode pengajuan (range tanggal mulai s/d tanggal selesai) dan jumlah hari
 */
function submitPengajuanKhusus(payload) {
  try {
    const ss = getActiveSpreadsheetSafely();
    if (!ss) return { success: false, message: "Spreadsheet aktif tidak ditemukan." };

    let sheet = getSheetSafely(ss, 'Pengajuan_Khusus', ['Pengajuan Khusus', 'pengajuan_khusus']);
    if (!sheet) {
      setupDatabase();
      sheet = getSheetSafely(ss, 'Pengajuan_Khusus', ['Pengajuan Khusus', 'pengajuan_khusus']);
    }

    const tglMulai = payload.tanggalMulai || payload.tanggal;
    const tglSelesai = payload.tanggalSelesai || tglMulai;

    if (!tglMulai || !tglSelesai) {
      return { success: false, message: "Tanggal mulai dan tanggal selesai wajib diisi!" };
    }

    if (tglMulai > tglSelesai) {
      return { success: false, message: "Tanggal mulai tidak boleh melebihi tanggal selesai!" };
    }

    // Periksa apakah header Pengajuan_Khusus sudah ada kolom Tanggal_Selesai dan Jumlah_Hari
    const pData = sheet.getDataRange().getValues();
    let hasRangeHeader = false;
    let colJumlahHari = -1;
    if (pData.length > 0) {
      const pHeaders = pData[0].map(h => String(h || '').toLowerCase().replace(/[\s_]+/g, ''));
      hasRangeHeader = pHeaders.some(h => h.includes('selesai') || h.includes('end'));
      colJumlahHari = pHeaders.findIndex(h => h.includes('jumlahhari') || (h.includes('hari') && !h.includes('mulai') && !h.includes('selesai')));
    }

    if (!hasRangeHeader) {
      sheet.getRange("1:1").clearContent();
      sheet.getRange(1, 1, 1, 7).setValues([[
        'ID_Pengajuan', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Jenis_Pengajuan', 'Alasan', 'Status', 'Jumlah_Hari'
      ]]).setFontWeight("bold").setBackground("#FFEA93");
      colJumlahHari = 6;
    } else if (colJumlahHari === -1) {
      const lastCol = sheet.getLastColumn();
      sheet.getRange(1, lastCol + 1).setValue('Jumlah_Hari').setFontWeight("bold").setBackground("#FFEA93");
      colJumlahHari = lastCol;
    }

    // Hitung jumlah hari kerja (mengecualikan Sabtu, Minggu, dan hari libur)
    let jumlahHariVal = parseNumberSafe(payload.jumlahHari);
    if (jumlahHariVal <= 0) {
      const liburDates = getHolidayDatesSet(ss, '').liburDates;
      const rangeDates = getDatesInRange(tglMulai, tglSelesai, liburDates);
      jumlahHariVal = rangeDates.length || 1;
    }

    const id = "REQ-" + Math.floor(Math.random() * 900000 + 100000);
    const rowValues = [id, tglMulai, tglSelesai, payload.jenis, payload.alasan, "Disetujui"];
    if (colJumlahHari >= 6) {
      rowValues.push(jumlahHariVal);
    }
    sheet.appendRow(rowValues);

    // Sinkronkan ke Log_Absensi jika ada baris tanggal yang cocok
    if (payload.jenis === 'Cuti' || payload.jenis === 'Dinas Luar') {
      applyPengajuanToLogAbsensi(ss, tglMulai, tglSelesai, payload.jenis, payload.alasan);
    }

    // Sinkronkan ke Data_Bulanan jika pengajuan adalah 'Tidak Isi Laporan'
    const jenisClean = String(payload.jenis || '').toLowerCase().replace(/[\s_]+/g, '');
    if (jenisClean.includes('tidakisilaporan')) {
      const periodePengajuan = extractPeriode(tglMulai, null);
      if (periodePengajuan) {
        updateDataBulananFromPengajuan(ss, periodePengajuan);
      }
    }

    const labelHari = jumlahHariVal > 0 ? ` (${jumlahHariVal} Hari)` : '';
    return { 
      success: true, 
      message: `Pengajuan ${payload.jenis}${labelHari} (${tglMulai} s/d ${tglSelesai}) Berhasil Didaftarkan!` 
    };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

/**
 * Ambil Data Tren 12 Bulan (Januari–Desember) untuk Tahun Tertentu
 * Digunakan oleh Card Tren Tahunan di Frontend
 * Mengembalikan array 12 titik data untuk 3 metrik: totalPotongan, avgDurasi, gajiBersih
 */
function getYearlyTrendData(year) {
  try {
    const months = [];
    const labels = ['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des'];

    for (let m = 1; m <= 12; m++) {
      const periodeStr = `${year}-${String(m).padStart(2, '0')}`;
      const data = getDashboardData(periodeStr);
      const s = data.summary || {};
      const stats = data.stats || {};

      const potonganTpp = s.potonganTppRp !== undefined ? s.potonganTppRp : (stats.potonganTppRp || 0);
      const gajiBersih  = s.gajiBersih    !== undefined ? s.gajiBersih    : (stats.gajiBersih    || 0);

      // avgDurasi dalam menit untuk kemudahan perbandingan
      const avgDurasiStr = s.avgDurasiKerja || stats.avgDurasiKerja || '0 Jam';
      let avgDurasiMenit = 0;
      const mH = avgDurasiStr.match(/(\d+)\s*Jam/i);
      const mM = avgDurasiStr.match(/(\d+)\s*Menit/i);
      if (mH) avgDurasiMenit += Number(mH[1]) * 60;
      if (mM) avgDurasiMenit += Number(mM[1]);

      months.push({
        label:         labels[m - 1],
        periode:       periodeStr,
        totalPotongan: potonganTpp,
        avgDurasiMenit: avgDurasiMenit,
        avgDurasiStr:  avgDurasiStr,
        gajiBersih:    gajiBersih,
        hasData:       (s.isConfigured || gajiBersih > 0 || potonganTpp > 0 || avgDurasiMenit > 0)
      });
    }

    return { success: true, year: year, months: months };
  } catch(e) {
    return { success: false, message: e.message, months: [] };
  }
}
