/**
 * SISTEM INFORMASI TPPK (TIM PENCEGAHAN DAN PENANGANAN KEKERASAN)
 * SD NEGERI KALIANYAR 1 - KECAMATAN WONOSALAM, KABUPATEN DEMAK
 * Sesuai Permendikbudristek No. 46 Tahun 2023
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('TPPK SD Negeri Kalianyar 1 - Kec. Wonosalam, Kab. Demak')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Mengambil data publik (Dashboard rekapitulasi, Struktur TPPK, Direktori Rujukan, Protokol Darurat)
 */
function getPublicData() {
  const ss = getSpreadsheet();
  const dashSheet = ss.getSheetByName('Dashboard_TPPK');
  
  const stats = {
    total: dashSheet ? (dashSheet.getRange('A6').getValue() || 0) : 0,
    proses: dashSheet ? (dashSheet.getRange('C6').getValue() || 0) : 0,
    selesai: dashSheet ? (dashSheet.getRange('E6').getValue() || 0) : 0,
    darurat: dashSheet ? (dashSheet.getRange('G6').getValue() || 0) : 0
  };

  const rekapJenis = [];
  if (dashSheet) {
    const jenisRange = dashSheet.getRange('B10:C17').getValues();
    jenisRange.forEach(r => {
      if (r[0]) {
        rekapJenis.push({
          jenis: String(r[0]).replace(/^,/, '').trim(),
          jumlah: r[1] || 0
        });
      }
    });
  }

  return {
    stats: stats,
    rekapJenis: rekapJenis,
    struktur: readTableRows(ss.getSheetByName('8_Struktur_TPPK_Sekolah'), 6, 10, 6),
    direktoriRujukan: readTableRows(ss.getSheetByName('5_Rujukan_Eksternal'), 7, 11, 10),
    protokolDarurat: readTableRows(ss.getSheetByName('7_Protokol_Darurat'), 7, 10, 9)
  };
}

/**
 * Helper membaca baris tabel tanpa baris kosong
 */
function readTableRows(sheet, startRow, endRow, numCols) {
  if (!sheet) return [];
  const maxR = Math.min(endRow, sheet.getLastRow());
  if (maxR < startRow) return [];
  const vals = sheet.getRange(startRow, 1, maxR - startRow + 1, numCols).getDisplayValues();
  return vals.filter(row => row.some(cell => cell && cell.trim() !== ''));
}

/**
 * Submit Form Aduan Publik ke Sheet 1_Penerimaan_Laporan
 */
function submitAduan(formData) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('1_Penerimaan_Laporan');
    if (!sheet) throw new Error('Sheet 1_Penerimaan_Laporan tidak ditemukan.');

    // Cari baris kosong pertama sebelum baris Total (baris 18) atau sisipkan baris baru jika penuh
    const totalMarkerRow = findTotalRow(sheet);
    let targetRow = -1;
    let countExisting = 0;

    for (let r = 6; r < totalMarkerRow; r++) {
      const tglVal = sheet.getRange(r, 2).getValue();
      if (tglVal && String(tglVal).trim() !== '') {
        countExisting++;
      } else if (targetRow === -1) {
        targetRow = r;
      }
    }

    // Jika slot baris 6..(totalMarkerRow-1) sudah penuh, sisipkan 1 baris baru di atas baris Total
    if (targetRow === -1) {
      sheet.insertRowBefore(totalMarkerRow);
      targetRow = totalMarkerRow;
      // Perbarui rumus COUNTA di baris Total yang bergeser ke bawah
      const newTotalRow = totalMarkerRow + 1;
      sheet.getRange(newTotalRow, 1).setFormula(`=COUNTA(B6:B${newTotalRow - 1})`);
      updateDashboardFormulas(ss, newTotalRow - 1, newTotalRow);
    }

    const nextNum = String(countExisting + 1).padStart(3, '0');
    const year = new Date().getFullYear();
    const noReg = `REG-${year}/${nextNum}`;

    const now = new Date();
    const tglStr = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyy-MM-dd');
    const jamStr = Utilities.formatDate(now, 'Asia/Jakarta', 'HH:mm');

    const identitasPelapor = formData.pilihanIdentitas === '1. Rahasiakan Identitas Saya'
      ? `Anonim (Dirahasiakan) - ${formData.peranPelapor || 'Pelapor'}`
      : `${formData.namaPelapor} (${formData.peranPelapor || 'Pelapor'}${formData.kontakPelapor ? ' | ' + formData.kontakPelapor : ''})`;

    // Tentukan tingkat risiko awal otomatis berdasarkan bentuk kekerasan
    let tingkatRisiko = 'Sedang';
    if (formData.bentukKekerasan === 'Kekerasan Seksual') {
      tingkatRisiko = 'Tinggi (Darurat)';
    } else if (formData.bentukKekerasan === 'Kekerasan Psikis' || formData.bentukKekerasan === 'Sosial/Emosional') {
      tingkatRisiko = 'Rendah-Sedang';
    }

    // Normalisasi label agar sinkron dengan formula COUNTIF di Dashboard_TPPK
    let bentukSheet = formData.bentukKekerasan;
    if (bentukSheet === 'Bullying (perundungan)') bentukSheet = 'Perundungan (Bullying)';
    if (bentukSheet === 'Cyberbullying') bentukSheet = ',Cyberbullying';

    const rowValues = [
      noReg,
      tglStr,
      jamStr,
      'Web App Aduan Online TPPK',
      identitasPelapor,
      formData.namaKorban || '-',
      bentukSheet,
      formData.namaTerlapor || '-',
      formData.lokasiWaktu || '-',
      formData.kronologi || '-',
      tingkatRisiko,
      'Dalam Proses',
      'Menunggu Verifikasi Petugas TPPK'
    ];

    sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);

    // Jika memilih Rahasiakan Identitas Saya, otomatis catat perlindungan di 6_Kerahasiaan_Keamanan
    if (formData.pilihanIdentitas === '1. Rahasiakan Identitas Saya') {
      catatPerlindunganAnonim(ss, noReg, tglStr);
    }

    return {
      success: true,
      noReg: noReg,
      pesan: `Laporan berhasil dikirim dengan Nomor Registrasi: ${noReg}. Tim TPPK SD Negeri Kalianyar 1 akan segera menindaklanjuti sesuai standar layanan.`
    };
  } catch (err) {
    return { success: false, pesan: 'Gagal menyimpan aduan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function findTotalRow(sheet) {
  const lastRow = sheet.getLastRow();
  for (let r = 6; r <= lastRow; r++) {
    const valB = String(sheet.getRange(r, 2).getValue());
    if (valB.indexOf('TOTAL LAPORAN TERDAFTAR') !== -1) {
      return r;
    }
  }
  return lastRow + 1;
}

function updateDashboardFormulas(ss, lastDataRow, totalRow) {
  const dash = ss.getSheetByName('Dashboard_TPPK');
  if (!dash) return;
  dash.getRange('A6').setFormula(`='1_Penerimaan_Laporan'!A${totalRow}`);
  dash.getRange('C6').setFormula(`=COUNTIF('1_Penerimaan_Laporan'!L6:L${lastDataRow},"Dalam Proses")`);
  dash.getRange('E6').setFormula(`=COUNTIF('1_Penerimaan_Laporan'!L6:L${lastDataRow},"Selesai")`);
  dash.getRange('G6').setFormula(`=COUNTIF('1_Penerimaan_Laporan'!K6:K${lastDataRow},"Tinggi (Darurat)")`);
  for (let r = 10; r <= 17; r++) {
    dash.getRange(`C${r}`).setFormula(`=COUNTIF('1_Penerimaan_Laporan'!$G$6:$G$${lastDataRow}, B${r})`);
  }
}

function catatPerlindunganAnonim(ss, noReg, tglStr) {
  const secSheet = ss.getSheetByName('6_Kerahasiaan_Keamanan');
  if (!secSheet) return;
  // Cari baris kosong sebelum Bagian B (baris 14)
  let bagBRow = 14;
  for (let r = 6; r <= secSheet.getLastRow(); r++) {
    if (String(secSheet.getRange(r, 1).getValue()).indexOf('BAGIAN B') !== -1) {
      bagBRow = r;
      break;
    }
  }
  let insertAt = bagBRow - 1;
  secSheet.insertRowBefore(insertAt);
  const kodePrt = `PRT-${new Date().getFullYear()}/${Math.floor(100 + Math.random() * 900)}`;
  secSheet.getRange(insertAt, 1, 1, 10).setValues([[
    kodePrt,
    noReg,
    'PELAPOR-ANONIM-WEB',
    'Pelapor Rahasia (Web)',
    'Identitas pelapor dirahasiakan penuh oleh sistem dan hanya diakses Ketua/Sekretaris TPPK.',
    'Potensi intimidasi atau tekanan psikologis jika identitas terbuka',
    'Anonimisasi kode registrasi & pembatasan akses dokumen kasus.',
    'Sekretaris TPPK',
    tglStr,
    'Dalam Proses'
  ]]);
}

/**
 * Validasi Login Admin berdasarkan Sheet Pengaturan_Auth
 */
function loginAdmin(username, password) {
  const ss = getSpreadsheet();
  const authSheet = ss.getSheetByName('Pengaturan_Auth');
  if (!authSheet) {
    return { success: false, pesan: 'Sheet Pengaturan_Auth tidak ditemukan.' };
  }

  const data = authSheet.getRange(2, 1, authSheet.getLastRow() - 1, 2).getValues();
  const inputUser = String(username || '').trim();
  const inputPass = String(password || '').trim();

  for (let i = 0; i < data.length; i++) {
    const dbUser = String(data[i][0] || '').trim();
    const dbPass = String(data[i][1] || '').trim();
    if (dbUser !== '' && dbUser.toLowerCase() === inputUser.toLowerCase() && dbPass === inputPass) {
      const token = Utilities.getUuid();
      CacheService.getScriptCache().put('ADMIN_TOKEN_' + token, dbUser, 21600); // 6 jam
      return {
        success: true,
        token: token,
        user: dbUser,
        pesan: 'Login berhasil! Selamat datang di Panel Admin TPPK SD Negeri Kalianyar 1.'
      };
    }
  }

  return { success: false, pesan: 'User/Email atau Password tidak sesuai. Silakan periksa kembali.' };
}

function verifyToken(token) {
  if (!token) return false;
  const user = CacheService.getScriptCache().get('ADMIN_TOKEN_' + token);
  return !!user;
}

/**
 * Mengambil seluruh data 7 Modul TPPK untuk Admin yang sudah login
 */
function getAdminAllData(token) {
  if (!verifyToken(token)) {
    throw new Error('Sesi berakhir atau tidak sah. Silakan login kembali.');
  }
  const ss = getSpreadsheet();
  const totalRow = findTotalRow(ss.getSheetByName('1_Penerimaan_Laporan'));

  return {
    mod1: readTableRows(ss.getSheetByName('1_Penerimaan_Laporan'), 6, totalRow - 1, 13),
    mod2: readTableRows(ss.getSheetByName('2_Pemeriksaan_Investigasi'), 6, 50, 12),
    mod3: readTableRows(ss.getSheetByName('3_Keputusan_Sanksi_Positif'), 6, 50, 12),
    mod4: readTableRows(ss.getSheetByName('4_Pendampingan_Pemulihan'), 6, 50, 11),
    mod5Dir: readTableRows(ss.getSheetByName('5_Rujukan_Eksternal'), 7, 11, 10),
    mod5Log: readTableRows(ss.getSheetByName('5_Rujukan_Eksternal'), 15, 60, 10),
    mod6Prt: readTableRows(ss.getSheetByName('6_Kerahasiaan_Keamanan'), 7, 25, 10),
    mod6Log: readTableRows(ss.getSheetByName('6_Kerahasiaan_Keamanan'), 16, 60, 10),
    mod7Sop: readTableRows(ss.getSheetByName('7_Protokol_Darurat'), 7, 10, 9),
    mod7Log: readTableRows(ss.getSheetByName('7_Protokol_Darurat'), 14, 60, 9)
  };
}

/**
 * Menyimpan / Menambah Data Modul TPPK oleh Admin (MOD-01 s.d. MOD-07)
 */
function saveAdminRecord(token, moduleKey, rowData) {
  if (!verifyToken(token)) {
    return { success: false, pesan: 'Sesi login habis. Silakan login ulang.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheetName = '';
    let startRow = 6;
    let endRow = 100;

    switch (moduleKey) {
      case 'MOD-01':
        sheetName = '1_Penerimaan_Laporan';
        break;
      case 'MOD-02':
        sheetName = '2_Pemeriksaan_Investigasi';
        break;
      case 'MOD-03':
        sheetName = '3_Keputusan_Sanksi_Positif';
        break;
      case 'MOD-04':
        sheetName = '4_Pendampingan_Pemulihan';
        break;
      case 'MOD-05':
        sheetName = '5_Rujukan_Eksternal';
        startRow = 15; // Bagian B: Register Log Rujukan
        break;
      case 'MOD-06-PRT':
        sheetName = '6_Kerahasiaan_Keamanan';
        startRow = 7;  // Bagian A: Perlindungan Saksi/Pelapor
        break;
      case 'MOD-06-LOG':
        sheetName = '6_Kerahasiaan_Keamanan';
        startRow = 16; // Bagian B: Log Kendali Keamanan Arsip
        break;
      case 'MOD-07':
        sheetName = '7_Protokol_Darurat';
        startRow = 14; // Bagian B: Log Aktivasi Protokol Darurat
        break;
      default:
        throw new Error('Modul tidak dikenali.');
    }

    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} tidak ditemukan.`);

    if (moduleKey === 'MOD-01') {
      const totalRow = findTotalRow(sheet);
      let targetRow = -1;
      for (let r = 6; r < totalRow; r++) {
        if (!sheet.getRange(r, 2).getValue()) {
          targetRow = r;
          break;
        }
      }
      if (targetRow === -1) {
        sheet.insertRowBefore(totalRow);
        targetRow = totalRow;
        const newTotalRow = totalRow + 1;
        sheet.getRange(newTotalRow, 1).setFormula(`=COUNTA(B6:B${newTotalRow - 1})`);
        updateDashboardFormulas(ss, newTotalRow - 1, newTotalRow);
      }
      sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else if (moduleKey === 'MOD-06-PRT') {
      // Cari baris Bagian B agar tidak menimpa Bagian B
      let bagBRow = 14;
      for (let r = 7; r <= sheet.getLastRow(); r++) {
        if (String(sheet.getRange(r, 1).getValue()).indexOf('BAGIAN B') !== -1) {
          bagBRow = r;
          break;
        }
      }
      sheet.insertRowBefore(bagBRow - 1);
      sheet.getRange(bagBRow - 1, 1, 1, rowData.length).setValues([rowData]);
    } else {
      const insertRow = Math.max(startRow, sheet.getLastRow() + 1);
      sheet.getRange(insertRow, 1, 1, rowData.length).setValues([rowData]);
    }

    return { success: true, pesan: 'Data berhasil disimpan ke sheet ' + sheetName };
  } catch (err) {
    return { success: false, pesan: 'Gagal menyimpan data: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Update Status Penanganan di Sheet 1_Penerimaan_Laporan
 */
function updateStatusKasus(token, noReg, statusBaru, petugasBaru) {
  if (!verifyToken(token)) {
    return { success: false, pesan: 'Sesi tidak sah.' };
  }
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('1_Penerimaan_Laporan');
  const totalRow = findTotalRow(sheet);
  for (let r = 6; r < totalRow; r++) {
    if (String(sheet.getRange(r, 1).getValue()).trim() === String(noReg).trim()) {
      sheet.getRange(r, 12).setValue(statusBaru);
      if (petugasBaru) sheet.getRange(r, 13).setValue(petugasBaru);
      return { success: true, pesan: `Status kasus ${noReg} diperbarui menjadi "${statusBaru}".` };
    }
  }
  return { success: false, pesan: 'Nomor Registrasi tidak ditemukan.' };
}