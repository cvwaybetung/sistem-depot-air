/**
 * =========================================================================
 * SISTEM PEMBUKUAN & AUDIT METERAN DEPOT AIR MINUM
 * Backend Google Apps Script (Bound to Google Sheets)
 * Cabang: Bacan, Kaliawi, Gedong Air
 * Timezone: Asia/Jakarta (WIB)
 * =========================================================================
 */

const TIMEZONE = 'Asia/Jakarta';
const DRIVE_FOLDER_NAME = 'FOTO_METERAN_DEPOT';
const BRANCHES = ['Bacan', 'Kaliawi', 'Gedong Air'];

const SHEET_NAMES = {
  OMSET: 'OMSET DEPOT',
  TRANSAKSI: 'TRANSAKSI',
  PENGELUARAN: 'Pengeluaran',
  STOK_TANGKI: 'STOK_TANGKI',
  SESI_AKTIF: 'SESI_AKTIF',
  SETTING: 'SETTING'
};

const OMSET_HEADER_ROW = 15;
const OMSET_DATA_START_ROW = 16;

// =========================================================================
// 1. INISIALISASI OTOMATIS (JALANKAN 1 KALI DI EDITOR APPS SCRIPT)
// =========================================================================

function setupAwalOtomatis() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = getTodayYMD_();
  const nowStr = getNowStr_();

  // 1. Folder Google Drive utama + izin Viewer publik (via link)
  const folder = getOrCreateDriveFolder_(DRIVE_FOLDER_NAME);
  try {
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('Peringatan setSharing folder utama: ' + err.message);
  }
  const folderId = folder.getId();
  PropertiesService.getScriptProperties().setProperty('FOLDER_ID', folderId);

  // Pre-create subfolder cabang
  BRANCHES.forEach(function (cabang) {
    const sub = getOrCreateSubfolder_(folder, cabang);
    try {
      sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (err) {
      Logger.log('Peringatan setSharing subfolder ' + cabang + ': ' + err.message);
    }
  });

  // 2. Pastikan auth secret tersedia
  getAuthSecret_();

  // 3. Tab 1: OMSET DEPOT
  const shOmset = getOrCreateSheet_(ss, SHEET_NAMES.OMSET);
  if (shOmset.getRange('A1').getValue() === '') {
    shOmset.getRange('A1:E2').merge();
    shOmset.getRange('A1').setValue('CATATAN PEMBUKUAN DEPOT')
      .setFontSize(16)
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    shOmset.getRange('A4').setValue('PEMASUKAN').setFontWeight('bold').setFontColor('#005AB5').setBackground('#E8F1FA');
    shOmset.getRange('B4').setFormula('=SUM(N16:N)').setFontWeight('bold').setFontColor('#005AB5').setBackground('#E8F1FA').setNumberFormat('Rp#,##0');

    shOmset.getRange('A7').setValue('PENGELUARAN').setFontWeight('bold').setFontColor('#D55E00').setBackground('#FFF0E6');
    shOmset.getRange('B7').setFormula('=SUM(Pengeluaran!F2:F)').setFontWeight('bold').setFontColor('#D55E00').setBackground('#FFF0E6').setNumberFormat('Rp#,##0');

    shOmset.getRange('D5').setValue('KAS').setFontWeight('bold').setFontColor('#111827').setBackground('#E8F1FA').setHorizontalAlignment('center');
    shOmset.getRange('E5').setFormula('=B4-B7').setFontWeight('bold').setFontSize(13).setFontColor('#005AB5').setBackground('#E8F1FA').setNumberFormat('Rp#,##0');
  }
  const omsetHeaders = [
    'TANGGAL', 'NAMA DEPOT', 'METERAN AWAL (L)', 'METERAN AKHIR (L)',
    'LITER KELUAR', 'QTY INPUT', 'QTY METERAN', 'SELISIH',
    'STATUS', 'ALASAN', 'HARGA BOS', 'JUMLAH',
    'UANG MAKAN', 'TOTAL', 'ID FOTO AWAL', 'ID FOTO AKHIR'
  ];
  if (shOmset.getRange(OMSET_HEADER_ROW, 1).getValue() === '') {
    shOmset.getRange(OMSET_HEADER_ROW, 1, 1, omsetHeaders.length)
      .setValues([omsetHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center')
      .setWrap(true);
    shOmset.setRowHeight(OMSET_HEADER_ROW, 36);
    shOmset.setFrozenRows(0);
    shOmset.getRange('C16:D1000').setNumberFormat('#,##0');
    shOmset.getRange('K16:N1000').setNumberFormat('Rp#,##0');
    shOmset.setColumnWidth(1, 110);
    shOmset.setColumnWidth(2, 120);
    shOmset.setColumnWidth(3, 130);
    shOmset.setColumnWidth(4, 130);
    shOmset.setColumnWidth(5, 110);
    shOmset.setColumnWidth(9, 130);
    shOmset.setColumnWidth(10, 180);
    shOmset.setColumnWidth(11, 110);
    shOmset.setColumnWidth(12, 125);
    shOmset.setColumnWidth(13, 120);
    shOmset.setColumnWidth(14, 130);
    shOmset.setColumnWidth(15, 160);
    shOmset.setColumnWidth(16, 160);
  }

  // 4. Tab 2: TRANSAKSI
  const shTrx = getOrCreateSheet_(ss, SHEET_NAMES.TRANSAKSI);
  if (shTrx.getRange('A1').getValue() === '') {
    const trxHeaders = [
      'ID_TRX', 'WAKTU_INPUT', 'TANGGAL_SESI', 'NAMA_DEPOT',
      'PJ', 'QTY_GALON', 'HARGA_JUAL', 'TOTAL_KOTOR'
    ];
    shTrx.getRange(1, 1, 1, trxHeaders.length)
      .setValues([trxHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center');
    shTrx.getRange('G2:H1000').setNumberFormat('Rp#,##0');
    shTrx.setFrozenRows(1);
    shTrx.autoResizeColumns(1, trxHeaders.length);
  }

  // 5. Tab 3: Pengeluaran
  const shPeng = getOrCreateSheet_(ss, SHEET_NAMES.PENGELUARAN);
  if (shPeng.getRange('A1').getValue() === '') {
    const pengHeaders = [
      'ID_KAS', 'TANGGAL', 'NAMA_DEPOT', 'DIINPUT_OLEH', 'KETERANGAN', 'NOMINAL'
    ];
    shPeng.getRange(1, 1, 1, pengHeaders.length)
      .setValues([pengHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#D55E00')
      .setHorizontalAlignment('center');
    shPeng.getRange('F2:F1000').setNumberFormat('Rp#,##0');
    shPeng.setFrozenRows(1);
    shPeng.autoResizeColumns(1, pengHeaders.length);
  }

  // 6. Tab 4: STOK_TANGKI
  const shStok = getOrCreateSheet_(ss, SHEET_NAMES.STOK_TANGKI);
  if (shStok.getRange('A1').getValue() === '') {
    const stokHeaders = [
      'ID_STOK', 'TANGGAL', 'NAMA_DEPOT', 'DIINPUT_OLEH', 'VOLUME_LITER', 'CATATAN'
    ];
    shStok.getRange(1, 1, 1, stokHeaders.length)
      .setValues([stokHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center');
    shStok.getRange('E2:E1000').setNumberFormat('#,##0');
    shStok.setFrozenRows(1);
    shStok.autoResizeColumns(1, stokHeaders.length);
  }

  // 7. Tab 5: SESI_AKTIF
  const shSesi = getOrCreateSheet_(ss, SHEET_NAMES.SESI_AKTIF);
  if (shSesi.getRange('A1').getValue() === '') {
    const sesiHeaders = [
      'NAMA_DEPOT', 'TANGGAL_SESI', 'METERAN_AWAL', 'STATUS_BUKA',
      'WAKTU_BUKA', 'ID_FOTO_AWAL', 'UPDATED_AT'
    ];
    shSesi.getRange(1, 1, 1, sesiHeaders.length)
      .setValues([sesiHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center');
    const sesiRows = BRANCHES.map(function (b) {
      return [b, "'" + today, 0, 'BELUM', '', '', "'" + nowStr];
    });
    shSesi.getRange(2, 1, sesiRows.length, sesiHeaders.length).setValues(sesiRows);
    shSesi.getRange('C2:C10').setNumberFormat('#,##0');
    shSesi.setFrozenRows(1);
    shSesi.autoResizeColumns(1, sesiHeaders.length);
  }

  // 8. Tab 6: SETTING
  const shSet = getOrCreateSheet_(ss, SHEET_NAMES.SETTING);
  if (shSet.getRange('A1').getValue() === '') {
    // Tabel A (Baris 1-4): Parameter Cabang
    const paramHeaders = [
      'NAMA_DEPOT', 'TARIF_BOS', 'PEMBAGI_LITER', 'UANG_MAKAN',
      'KAPASITAS_TOREN_L', 'STOK_AWAL_TOREN_L', 'METERAN_AWAL_MULAI', 'NO_WA_BOS'
    ];
    const paramRows = [
      ['Bacan', 3000, 20, 20000, 5000, 5000, 0, '628000000000'],
      ['Kaliawi', 3000, 20, 20000, 5000, 5000, 0, '628000000000'],
      ['Gedong Air', 3000, 21, 25000, 5000, 5000, 0, '628000000000']
    ];
    shSet.getRange(1, 1, 1, paramHeaders.length)
      .setValues([paramHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#005AB5')
      .setHorizontalAlignment('center');
    shSet.getRange(2, 1, paramRows.length, paramHeaders.length).setValues(paramRows);
    shSet.getRange('B2:B4').setNumberFormat('Rp#,##0');
    shSet.getRange('D2:D4').setNumberFormat('Rp#,##0');
    shSet.getRange('E2:F4').setNumberFormat('#,##0');
    shSet.getRange('G2:G4').setNumberFormat('#,##0');
    shSet.getRange('H2:H4').setNumberFormat('@');
  }

  if (shSet.getRange('A7').getValue() === '') {
    // Tabel B (Baris 7-11): Akun Login
    const userHeaders = ['USERNAME', 'PASSWORD', 'NAMA_PJ', 'ROLE', 'CABANG'];
    const userRows = [
      ['bos', 'bos123', 'Owner Depot', 'OWNER', 'ALL'],
      ['sandi', 'sandi123', 'Sandi', 'KARYAWAN', 'Bacan'],
      ['david', 'david123', 'David', 'KARYAWAN', 'Gedong Air'],
      ['kaliawi', 'kaliawi123', 'PJ Kaliawi', 'KARYAWAN', 'Kaliawi']
    ];
    shSet.getRange(7, 1, 1, userHeaders.length)
      .setValues([userHeaders])
      .setFontWeight('bold')
      .setFontColor('#FFFFFF')
      .setBackground('#111827')
      .setHorizontalAlignment('center');
    shSet.getRange(8, 1, userRows.length, userHeaders.length).setValues(userRows);
    shSet.getRange('B8:B11').setNumberFormat('@');
  }

  // Tabel C (Baris 14-17): Info Folder Drive (selalu diperbarui tanpa menyentuh Tabel A & B)
  shSet.getRange(14, 1, 1, 2)
    .setValues([['KUNCI_SISTEM', 'NILAI']])
    .setFontWeight('bold')
    .setFontColor('#FFFFFF')
    .setBackground('#005AB5');
  shSet.getRange(15, 1, 3, 2).setValues([
    ['FOLDER_ID', folderId],
    ['FOLDER_URL', folder.getUrl()],
    ['SETUP_TERAKHIR', "'" + nowStr]
  ]);
  shSet.autoResizeColumns(1, 8);

  // Pastikan formula di OMSET DEPOT tetap utuh
  shOmset.getRange('B4').setFormula('=SUM(N16:N)');
  shOmset.getRange('B7').setFormula('=SUM(Pengeluaran!F2:F)');
  shOmset.getRange('E5').setFormula('=B4-B7');

  // Hapus Sheet1 bawaan jika kosong dan tidak dibutuhkan
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    const hasData = defaultSheet.getLastRow() > 0 || defaultSheet.getLastColumn() > 0;
    if (!hasData) {
      ss.deleteSheet(defaultSheet);
    }
  }

  // Urutkan tab
  const ordered = [
    SHEET_NAMES.OMSET,
    SHEET_NAMES.TRANSAKSI,
    SHEET_NAMES.PENGELUARAN,
    SHEET_NAMES.STOK_TANGKI,
    SHEET_NAMES.SESI_AKTIF,
    SHEET_NAMES.SETTING
  ];
  ordered.forEach(function (name, idx) {
    const sh = ss.getSheetByName(name);
    if (sh) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(idx + 1);
    }
  });
  ss.setActiveSheet(shOmset);

  Logger.log('Setup selesai! Spreadsheet: ' + ss.getUrl());
  Logger.log('FOLDER_ID: ' + folderId + ' | URL: ' + folder.getUrl());
  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    folderId: folderId,
    folderUrl: folder.getUrl()
  };
}

// =========================================================================
// 2. HTTP HANDLERS (CORS-FRIENDLY: text/plain;charset=utf-8 JSON)
// =========================================================================

function doGet(e) {
  const result = {
    ok: true,
    service: 'Sistem Pembukuan Depot Air Minum',
    time: getNowStr_(),
    timezone: TIMEZONE
  };
  return jsonResponse_(result);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Request kosong atau tidak valid.' });
    }

    const body = JSON.parse(e.postData.contents);
    const action = String(body.action || '').trim();
    const payload = body.payload || {};

    if (action === 'ping') {
      return jsonResponse_({ ok: true, time: getNowStr_() });
    }

    if (action === 'login') {
      return jsonResponse_(handleLogin_(payload));
    }

    // Semua endpoint selain ping & login wajib autentikasi token
    const user = verifyAuthToken_(payload.token);
    if (!user) {
      return jsonResponse_({
        ok: false,
        authError: true,
        error: 'Sesi login berakhir atau tidak valid. Silakan login ulang.'
      });
    }

    // Endpoint baca (tanpa lock)
    if (action === 'getDashboard') {
      return jsonResponse_(handleGetDashboard_(user, payload));
    }

    // Semua operasi tulis wajib LockService
    const lock = LockService.getScriptLock();
    const locked = lock.tryLock(15000);
    if (!locked) {
      return jsonResponse_({
        ok: false,
        error: 'Server sedang sibuk menyimpan data cabang lain. Silakan coba beberapa detik lagi.'
      });
    }

    try {
      switch (action) {
        case 'simpanTransaksi':
          return jsonResponse_(handleSimpanTransaksi_(user, payload));
        case 'hapusTransaksi':
          return jsonResponse_(handleHapusTransaksi_(user, payload));
        case 'bukaToko':
          return jsonResponse_(handleBukaToko_(user, payload));
        case 'tutupBuku':
          return jsonResponse_(handleTutupBuku_(user, payload));
        case 'simpanPengeluaran':
          return jsonResponse_(handleSimpanPengeluaran_(user, payload));
        case 'hapusPengeluaran':
          return jsonResponse_(handleHapusPengeluaran_(user, payload));
        case 'simpanStokTangki':
          return jsonResponse_(handleSimpanStokTangki_(user, payload));
        case 'updateSetting':
          return jsonResponse_(handleUpdateSetting_(user, payload));
        default:
          return jsonResponse_({ ok: false, error: 'Aksi tidak dikenal: ' + action });
      }
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    Logger.log('ERROR doPost: ' + (err.stack || err.message));
    return jsonResponse_({
      ok: false,
      error: err.message || 'Terjadi kesalahan pada server.'
    });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// =========================================================================
// 3. AUTENTIKASI & TOKEN HMAC
// =========================================================================

function getAuthSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('AUTH_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + '-' + Utilities.getUuid();
    props.setProperty('AUTH_SECRET', secret);
  }
  return secret;
}

function hashPasswordShort_(pw) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw || ''));
  return Utilities.base64EncodeWebSafe(digest).slice(0, 12);
}

function createAuthToken_(userObj, password) {
  const exp = Date.now() + 30 * 24 * 60 * 60 * 1000; // 30 hari
  const data = {
    u: userObj.username,
    ph: hashPasswordShort_(password),
    exp: exp
  };
  const payloadB64 = Utilities.base64EncodeWebSafe(JSON.stringify(data));
  const sig = Utilities.computeHmacSha256Signature(payloadB64, getAuthSecret_());
  const sigB64 = Utilities.base64EncodeWebSafe(sig);
  return payloadB64 + '.' + sigB64;
}

function verifyAuthToken_(token) {
  if (!token || typeof token !== 'string' || token.indexOf('.') === -1) return null;
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const payloadB64 = parts[0];
  const sigB64 = parts[1];

  const expectedSig = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(payloadB64, getAuthSecret_())
  );
  if (sigB64 !== expectedSig) return null;

  let data;
  try {
    const jsonStr = Utilities.newBlob(Utilities.base64DecodeWebSafe(payloadB64)).getDataAsString();
    data = JSON.parse(jsonStr);
  } catch (e) {
    return null;
  }
  if (!data || !data.u || !data.exp || Date.now() > data.exp) return null;

  const users = readUsers_();
  const matched = users.find(function (u) {
    return u.username.toLowerCase() === String(data.u).toLowerCase();
  });
  if (!matched) return null;
  if (hashPasswordShort_(matched.password) !== data.ph) return null;

  return {
    username: matched.username,
    namaPj: matched.namaPj,
    role: matched.role,
    cabang: matched.cabang
  };
}

function handleLogin_(payload) {
  const username = String(payload.username || '').trim().toLowerCase();
  const password = String(payload.password || '').trim();
  if (!username || !password) {
    return { ok: false, error: 'Username dan password wajib diisi.' };
  }
  const users = readUsers_();
  const found = users.find(function (u) {
    return u.username.toLowerCase() === username && String(u.password) === password;
  });
  if (!found) {
    return { ok: false, error: 'Username atau password salah.' };
  }
  const userObj = {
    username: found.username,
    namaPj: found.namaPj,
    role: found.role,
    cabang: found.cabang
  };
  const token = createAuthToken_(userObj, found.password);
  return {
    ok: true,
    token: token,
    user: userObj,
    spreadsheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    serverTime: getNowStr_()
  };
}

// =========================================================================
// 4. GET DASHBOARD (KARYAWAN & BOS)
// =========================================================================

function handleGetDashboard_(user, payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  migrateMeteranHeadersToLiter_(ss);
  const settingsMap = readBranchSettingsMap_();
  const sesiMap = readSesiAktifMap_();
  const allOmset = readAllOmset_();
  const allTrx = readAllTransaksi_();
  const allPeng = readAllPengeluaran_();
  const allStok = readAllStokTangki_();

  const isOwner = user.role === 'OWNER';
  const targetCabang = isOwner ? String(payload.cabang || 'SEMUA') : user.cabang;

  // Hitung jumlah tutup buku per cabang untuk menentukan METERAN_AWAL efektif
  const omsetCountByBranch = {};
  const literKeluarByBranch = {};
  BRANCHES.forEach(function (b) {
    omsetCountByBranch[b] = 0;
    literKeluarByBranch[b] = 0;
  });
  let totalPemasukanAll = 0;
  allOmset.forEach(function (row) {
    totalPemasukanAll += row.total;
    if (omsetCountByBranch[row.namaDepot] !== undefined) {
      omsetCountByBranch[row.namaDepot] += 1;
      literKeluarByBranch[row.namaDepot] += row.literKeluar;
    }
  });

  let totalPengeluaranAll = 0;
  allPeng.forEach(function (row) {
    totalPengeluaranAll += row.nominal;
  });

  const stokMasukByBranch = {};
  BRANCHES.forEach(function (b) {
    stokMasukByBranch[b] = 0;
  });
  allStok.forEach(function (row) {
    if (stokMasukByBranch[row.namaDepot] !== undefined) {
      stokMasukByBranch[row.namaDepot] += row.volumeLiter;
    }
  });

  // Status toren semua cabang (atau 1 cabang untuk karyawan)
  const torenAll = BRANCHES.map(function (b) {
    const cfg = settingsMap[b] || defaultBranchSetting_(b);
    const stokAwal = Number(cfg.stokAwalTorenL) || 0;
    const masuk = Number(stokMasukByBranch[b]) || 0;
    const keluar = Number(literKeluarByBranch[b]) || 0;
    const sisa = Math.round(stokAwal + masuk - keluar);
    const kap = Number(cfg.kapasitasTorenL) || 5000;
    const persen = kap > 0 ? Math.max(0, Math.min(100, Math.round((sisa / kap) * 100))) : 0;
    return {
      namaDepot: b,
      kapasitasLiter: kap,
      stokAwalLiter: stokAwal,
      totalMasukLiter: masuk,
      totalKeluarLiter: keluar,
      sisaLiter: sisa,
      persen: persen,
      statusRendah: persen < 25
    };
  });

  // Sesi aktif efektif per cabang
  const sesiEfektif = {};
  BRANCHES.forEach(function (b) {
    const rawSesi = sesiMap[b] || {
      namaDepot: b,
      tanggalSesi: getTodayYMD_(),
      meteranAwal: 0,
      statusBuka: 'BELUM',
      waktuBuka: '',
      idFotoAwal: '',
      updatedAt: ''
    };
    const cfg = settingsMap[b] || defaultBranchSetting_(b);
    const effectiveMeteranAwal = computeEffectiveMeteranAwal_(rawSesi, cfg, omsetCountByBranch[b] || 0);
    sesiEfektif[b] = {
      namaDepot: b,
      tanggalSesi: rawSesi.tanggalSesi,
      meteranAwal: effectiveMeteranAwal,
      statusBuka: rawSesi.statusBuka,
      waktuBuka: rawSesi.waktuBuka,
      idFotoAwal: rawSesi.idFotoAwal,
      updatedAt: rawSesi.updatedAt,
      sudahPernahTutupBuku: (omsetCountByBranch[b] || 0) > 0
    };
  });

  if (!isOwner) {
    const b = user.cabang;
    const cfg = settingsMap[b] || defaultBranchSetting_(b);
    const sesi = sesiEfektif[b] || sesiEfektif['Bacan'];
    const trxSesi = allTrx.filter(function (t) {
      return t.namaDepot === b && t.tanggalSesi === sesi.tanggalSesi;
    }).reverse();

    let qtyInputSesi = 0;
    const trxSesiPublic = trxSesi.map(function (t) {
      qtyInputSesi += t.qtyGalon;
      return {
        idTrx: t.idTrx,
        waktuInput: t.waktuInput,
        tanggalSesi: t.tanggalSesi,
        namaDepot: t.namaDepot,
        pj: t.pj,
        qtyGalon: t.qtyGalon,
        hargaJual: t.hargaJual
      };
    });

    const pengBranch = allPeng.filter(function (p) {
      return p.namaDepot === b;
    }).reverse();

    const pengByDate = {};
    pengBranch.forEach(function (p) {
      pengByDate[p.tanggal] = (pengByDate[p.tanggal] || 0) + p.nominal;
    });
    const pengeluaranSesi = pengByDate[sesi.tanggalSesi] || 0;

    const omsetBranch = allOmset.filter(function (o) {
      return o.namaDepot === b;
    }).map(function (o) {
      const pengHari = pengByDate[o.tanggal] || 0;
      return {
        tanggal: o.tanggal,
        namaDepot: o.namaDepot,
        meteranAwal: o.meteranAwal,
        meteranAkhir: o.meteranAkhir,
        literKeluar: o.literKeluar,
        qtyInput: o.qtyInput,
        qtyMeteran: o.qtyMeteran,
        selisih: o.selisih,
        status: o.status,
        alasan: o.alasan,
        hargaBos: o.hargaBos,
        jumlah: o.jumlah,
        uangMakan: o.uangMakan,
        total: o.total,
        pengeluaranHariIniTotal: pengHari,
        setoranFisik: o.total - pengHari,
        idFotoAwal: o.idFotoAwal,
        idFotoAkhir: o.idFotoAkhir
      };
    }).reverse();

    const stokBranch = allStok.filter(function (s) {
      return s.namaDepot === b;
    }).reverse();

    const torenBranch = torenAll.find(function (t) { return t.namaDepot === b; }) || torenAll[0];

    const estimasiSetoranByInput = (qtyInputSesi * cfg.tarifBos) - cfg.uangMakan;
    const estimasiSetoranFisik = estimasiSetoranByInput - pengeluaranSesi;

    return {
      ok: true,
      role: 'KARYAWAN',
      serverTime: getNowStr_(),
      user: user,
      cabang: b,
      setting: cfg,
      sesiAktif: sesi,
      toren: torenBranch,
      transaksiSesi: trxSesiPublic,
      ringkasanSesi: {
        qtyInput: qtyInputSesi,
        tarifBos: cfg.tarifBos,
        pembagiLiter: cfg.pembagiLiter,
        uangMakan: cfg.uangMakan,
        pengeluaranSesi: pengeluaranSesi,
        estimasiSetoranByInput: estimasiSetoranByInput,
        estimasiSetoranFisik: estimasiSetoranFisik
      },
      riwayatOmset: omsetBranch,
      pengeluaran: pengBranch,
      stokTangki: stokBranch
    };
  }

  // ---- Response untuk OWNER (BOS) ----
  const filterBulan = String(payload.bulan || '').trim(); // YYYY-MM
  const filterTanggal = String(payload.tanggal || '').trim(); // YYYY-MM-DD

  const matchFilter = function (tgl, depot) {
    if (targetCabang && targetCabang !== 'SEMUA' && depot !== targetCabang) return false;
    if (filterTanggal && tgl !== filterTanggal) return false;
    if (filterBulan && String(tgl).indexOf(filterBulan) !== 0) return false;
    return true;
  };

  // Hitung uang kotor per (cabang|tanggal) dan total keseluruhan
  const uangKotorByBranchDate = {};
  let totalUangKotorAll = 0;
  let uangKotorFiltered = 0;
  allTrx.forEach(function (t) {
    totalUangKotorAll += t.totalKotor;
    const key = t.namaDepot + '|' + t.tanggalSesi;
    uangKotorByBranchDate[key] = (uangKotorByBranchDate[key] || 0) + t.totalKotor;
    if (matchFilter(t.tanggalSesi, t.namaDepot)) {
      uangKotorFiltered += t.totalKotor;
    }
  });

  // Hitung pengeluaran per (cabang|tanggal) untuk menampilkan Uang Fisik Disetor
  const pengByBranchDate = {};
  allPeng.forEach(function (p) {
    const key = p.namaDepot + '|' + p.tanggal;
    pengByBranchDate[key] = (pengByBranchDate[key] || 0) + p.nominal;
  });

  const filteredOmset = allOmset.filter(function (o) {
    return matchFilter(o.tanggal, o.namaDepot);
  }).map(function (o) {
    const key = o.namaDepot + '|' + o.tanggal;
    const pengHari = pengByBranchDate[key] || 0;
    return {
      tanggal: o.tanggal,
      namaDepot: o.namaDepot,
      meteranAwal: o.meteranAwal,
      meteranAkhir: o.meteranAkhir,
      literKeluar: o.literKeluar,
      qtyInput: o.qtyInput,
      qtyMeteran: o.qtyMeteran,
      selisih: o.selisih,
      status: o.status,
      alasan: o.alasan,
      hargaBos: o.hargaBos,
      jumlah: o.jumlah,
      uangMakan: o.uangMakan,
      total: o.total,
      pengeluaranHariIniTotal: pengHari,
      setoranFisik: o.total - pengHari,
      uangKotor: uangKotorByBranchDate[key] || 0,
      idFotoAwal: o.idFotoAwal,
      idFotoAkhir: o.idFotoAkhir
    };
  }).reverse();

  const filteredPeng = allPeng.filter(function (p) {
    return matchFilter(p.tanggal, p.namaDepot);
  }).reverse();

  const filteredStok = allStok.filter(function (s) {
    return matchFilter(s.tanggal, s.namaDepot);
  }).reverse();

  let pemasukanFiltered = 0;
  let qtyMeteranFiltered = 0;
  let minusCountFiltered = 0;
  filteredOmset.forEach(function (o) {
    pemasukanFiltered += o.total;
    qtyMeteranFiltered += o.qtyMeteran;
    if (o.selisih < 0) minusCountFiltered += 1;
  });

  let pengeluaranFiltered = 0;
  filteredPeng.forEach(function (p) {
    pengeluaranFiltered += p.nominal;
  });

  // ---- Bangun Laporan Keseluruhan & Laporan Bulanan ----
  const createEmptyStats_ = function (label) {
    return {
      namaDepot: label || '',
      jumlahTutupBuku: 0,
      qtyInput: 0,
      qtyMeteran: 0,
      literKeluar: 0,
      stokMasukLiter: 0,
      uangKotor: 0,
      setoranBos: 0,
      pengeluaran: 0,
      kasBersih: 0,
      minusCount: 0
    };
  };

  const overallStats = createEmptyStats_('SEMUA');
  const overallBranchMap = {};
  BRANCHES.forEach(function (b) { overallBranchMap[b] = createEmptyStats_(b); });
  let overallPengPusat = 0;

  const monthlyMap = {};
  const ensureMonth_ = function (ym) {
    if (!ym || ym.length < 7) return null;
    const key = ym.slice(0, 7);
    if (!monthlyMap[key]) {
      const mBranch = {};
      BRANCHES.forEach(function (b) { mBranch[b] = createEmptyStats_(b); });
      monthlyMap[key] = {
        bulan: key,
        overall: createEmptyStats_('SEMUA'),
        branchMap: mBranch,
        pengeluaranPusat: 0
      };
    }
    return monthlyMap[key];
  };

  allOmset.forEach(function (o) {
    overallStats.jumlahTutupBuku += 1;
    overallStats.qtyInput += o.qtyInput;
    overallStats.qtyMeteran += o.qtyMeteran;
    overallStats.literKeluar += o.literKeluar;
    overallStats.setoranBos += o.total;
    if (o.selisih < 0) overallStats.minusCount += 1;

    if (overallBranchMap[o.namaDepot]) {
      const cb = overallBranchMap[o.namaDepot];
      cb.jumlahTutupBuku += 1;
      cb.qtyInput += o.qtyInput;
      cb.qtyMeteran += o.qtyMeteran;
      cb.literKeluar += o.literKeluar;
      cb.setoranBos += o.total;
      if (o.selisih < 0) cb.minusCount += 1;
    }

    const mo = ensureMonth_(o.tanggal);
    if (mo) {
      mo.overall.jumlahTutupBuku += 1;
      mo.overall.qtyInput += o.qtyInput;
      mo.overall.qtyMeteran += o.qtyMeteran;
      mo.overall.literKeluar += o.literKeluar;
      mo.overall.setoranBos += o.total;
      if (o.selisih < 0) mo.overall.minusCount += 1;
      if (mo.branchMap[o.namaDepot]) {
        const mb = mo.branchMap[o.namaDepot];
        mb.jumlahTutupBuku += 1;
        mb.qtyInput += o.qtyInput;
        mb.qtyMeteran += o.qtyMeteran;
        mb.literKeluar += o.literKeluar;
        mb.setoranBos += o.total;
        if (o.selisih < 0) mb.minusCount += 1;
      }
    }
  });

  allTrx.forEach(function (t) {
    overallStats.uangKotor += t.totalKotor;
    if (overallBranchMap[t.namaDepot]) {
      overallBranchMap[t.namaDepot].uangKotor += t.totalKotor;
    }
    const mo = ensureMonth_(t.tanggalSesi);
    if (mo) {
      mo.overall.uangKotor += t.totalKotor;
      if (mo.branchMap[t.namaDepot]) {
        mo.branchMap[t.namaDepot].uangKotor += t.totalKotor;
      }
    }
  });

  allPeng.forEach(function (p) {
    overallStats.pengeluaran += p.nominal;
    if (p.namaDepot === 'PUSAT') {
      overallPengPusat += p.nominal;
    } else if (overallBranchMap[p.namaDepot]) {
      overallBranchMap[p.namaDepot].pengeluaran += p.nominal;
    }
    const mo = ensureMonth_(p.tanggal);
    if (mo) {
      mo.overall.pengeluaran += p.nominal;
      if (p.namaDepot === 'PUSAT') {
        mo.pengeluaranPusat += p.nominal;
      } else if (mo.branchMap[p.namaDepot]) {
        mo.branchMap[p.namaDepot].pengeluaran += p.nominal;
      }
    }
  });

  allStok.forEach(function (s) {
    overallStats.stokMasukLiter += s.volumeLiter;
    if (overallBranchMap[s.namaDepot]) {
      overallBranchMap[s.namaDepot].stokMasukLiter += s.volumeLiter;
    }
    const mo = ensureMonth_(s.tanggal);
    if (mo) {
      mo.overall.stokMasukLiter += s.volumeLiter;
      if (mo.branchMap[s.namaDepot]) {
        mo.branchMap[s.namaDepot].stokMasukLiter += s.volumeLiter;
      }
    }
  });

  overallStats.kasBersih = overallStats.setoranBos - overallStats.pengeluaran;
  const overallPerCabang = BRANCHES.map(function (b) {
    const cb = overallBranchMap[b];
    cb.kasBersih = cb.setoranBos - cb.pengeluaran;
    return cb;
  });

  const laporanKeseluruhan = {
    overall: overallStats,
    perCabang: overallPerCabang,
    pengeluaranPusat: overallPengPusat
  };

  const laporanBulanan = Object.keys(monthlyMap).sort().reverse().map(function (ym) {
    const mo = monthlyMap[ym];
    mo.overall.kasBersih = mo.overall.setoranBos - mo.overall.pengeluaran;
    const perCabang = BRANCHES.map(function (b) {
      const mb = mo.branchMap[b];
      mb.kasBersih = mb.setoranBos - mb.pengeluaran;
      return mb;
    });
    return {
      bulan: ym,
      jumlahTutupBuku: mo.overall.jumlahTutupBuku,
      qtyInput: mo.overall.qtyInput,
      qtyMeteran: mo.overall.qtyMeteran,
      literKeluar: mo.overall.literKeluar,
      stokMasukLiter: mo.overall.stokMasukLiter,
      uangKotor: mo.overall.uangKotor,
      setoranBos: mo.overall.setoranBos,
      pengeluaran: mo.overall.pengeluaran,
      kasBersih: mo.overall.kasBersih,
      minusCount: mo.overall.minusCount,
      pengeluaranPusat: mo.pengeluaranPusat,
      perCabang: perCabang
    };
  });

  // Ringkasan sesi berjalan hari ini per cabang untuk Bos
  const sesiSummaryBos = BRANCHES.map(function (b) {
    const sesi = sesiEfektif[b];
    const cfg = settingsMap[b] || defaultBranchSetting_(b);
    let qtyInput = 0;
    let uangKotor = 0;
    allTrx.forEach(function (t) {
      if (t.namaDepot === b && t.tanggalSesi === sesi.tanggalSesi) {
        qtyInput += t.qtyGalon;
        uangKotor += t.totalKotor;
      }
    });
    return {
      namaDepot: b,
      tanggalSesi: sesi.tanggalSesi,
      statusBuka: sesi.statusBuka,
      meteranAwal: sesi.meteranAwal,
      idFotoAwal: sesi.idFotoAwal,
      waktuBuka: sesi.waktuBuka,
      qtyInput: qtyInput,
      uangKotor: uangKotor,
      tarifBos: cfg.tarifBos,
      pembagiLiter: cfg.pembagiLiter,
      uangMakan: cfg.uangMakan
    };
  });

  return {
    ok: true,
    role: 'OWNER',
    serverTime: getNowStr_(),
    user: user,
    spreadsheetUrl: ss.getUrl(),
    folderId: PropertiesService.getScriptProperties().getProperty('FOLDER_ID') || '',
    summaryAll: {
      pemasukan: totalPemasukanAll,
      uangKotor: totalUangKotorAll,
      pengeluaran: totalPengeluaranAll,
      kas: totalPemasukanAll - totalPengeluaranAll
    },
    summaryFiltered: {
      pemasukan: pemasukanFiltered,
      uangKotor: uangKotorFiltered,
      pengeluaran: pengeluaranFiltered,
      kas: pemasukanFiltered - pengeluaranFiltered,
      qtyMeteran: qtyMeteranFiltered,
      minusCount: minusCountFiltered
    },
    torenAll: torenAll,
    sesiAll: sesiSummaryBos,
    settings: BRANCHES.map(function (b) { return settingsMap[b] || defaultBranchSetting_(b); }),
    riwayatOmset: filteredOmset,
    pengeluaran: filteredPeng,
    pengeluaranAllForPdf: allPeng.slice().reverse(),
    stokTangki: filteredStok,
    laporanKeseluruhan: laporanKeseluruhan,
    laporanBulanan: laporanBulanan
  };
}

// =========================================================================
// 5. OPERASI TULIS (DILINDUNGI LOCKSERVICE)
// =========================================================================

function handleSimpanTransaksi_(user, payload) {
  const cabang = user.role === 'OWNER' ? String(payload.cabang || '').trim() : user.cabang;
  if (BRANCHES.indexOf(cabang) === -1) {
    return { ok: false, error: 'Cabang tidak valid.' };
  }
  const qtyGalon = Math.round(parseNumberID_(payload.qtyGalon));
  const hargaJual = Math.round(parseNumberID_(payload.hargaJual));
  if (!qtyGalon || qtyGalon <= 0) {
    return { ok: false, error: 'Jumlah galon harus lebih dari 0.' };
  }
  if (!hargaJual || hargaJual < 0) {
    return { ok: false, error: 'Harga jual tidak valid.' };
  }

  const sesiMap = readSesiAktifMap_();
  const sesi = sesiMap[cabang];
  const tanggalSesi = (sesi && sesi.tanggalSesi) ? sesi.tanggalSesi : getTodayYMD_();
  const totalKotor = qtyGalon * hargaJual;
  const idTrx = 'TRX-' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
  const waktuInput = getNowStr_();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shTrx = getOrCreateSheet_(ss, SHEET_NAMES.TRANSAKSI);
  const nextRow = Math.max(shTrx.getLastRow() + 1, 2);
  shTrx.getRange(nextRow, 1, 1, 8).setValues([[
    idTrx,
    "'" + waktuInput,
    "'" + tanggalSesi,
    cabang,
    user.namaPj,
    qtyGalon,
    hargaJual,
    totalKotor
  ]]);
  shTrx.getRange(nextRow, 7, 1, 2).setNumberFormat('Rp#,##0');

  return {
    ok: true,
    message: 'Transaksi +' + qtyGalon + ' galon berhasil dicatat.',
    transaksi: {
      idTrx: idTrx,
      waktuInput: waktuInput,
      tanggalSesi: tanggalSesi,
      namaDepot: cabang,
      pj: user.namaPj,
      qtyGalon: qtyGalon,
      hargaJual: hargaJual,
      totalKotor: totalKotor
    }
  };
}

function handleHapusTransaksi_(user, payload) {
  const idTrx = String(payload.idTrx || '').trim();
  if (!idTrx) return { ok: false, error: 'ID transaksi kosong.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shTrx = ss.getSheetByName(SHEET_NAMES.TRANSAKSI);
  if (!shTrx || shTrx.getLastRow() < 2) {
    return { ok: false, error: 'Transaksi tidak ditemukan.' };
  }

  const sesiMap = readSesiAktifMap_();
  const lastRow = shTrx.getLastRow();
  const values = shTrx.getRange(2, 1, lastRow - 1, 8).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === idTrx) {
      const rowCabang = String(values[i][3]);
      const rowTglSesi = formatDateYMD_(values[i][2]);
      if (user.role !== 'OWNER') {
        if (rowCabang !== user.cabang) {
          return { ok: false, error: 'Tidak punya akses menghapus transaksi cabang lain.' };
        }
        const sesi = sesiMap[user.cabang];
        if (sesi && rowTglSesi !== sesi.tanggalSesi) {
          return { ok: false, error: 'Transaksi sesi yang sudah ditutup tidak dapat dihapus.' };
        }
      }
      shTrx.deleteRow(i + 2);
      return { ok: true, message: 'Transaksi berhasil dihapus.' };
    }
  }
  return { ok: false, error: 'Transaksi tidak ditemukan.' };
}

function handleBukaToko_(user, payload) {
  const cabang = user.role === 'OWNER' ? String(payload.cabang || '').trim() : user.cabang;
  if (BRANCHES.indexOf(cabang) === -1) {
    return { ok: false, error: 'Cabang tidak valid.' };
  }
  if (!payload.fotoBase64) {
    return { ok: false, error: 'Foto meteran buka toko wajib diambil dari kamera.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSesi = getOrCreateSheet_(ss, SHEET_NAMES.SESI_AKTIF);
  const settingsMap = readBranchSettingsMap_();
  const cfg = settingsMap[cabang] || defaultBranchSetting_(cabang);
  const omsetCount = countOmsetForBranch_(cabang);
  const sesiRow = findOrCreateSesiRow_(shSesi, cabang);
  const rawSesi = rowToSesiObj_(shSesi.getRange(sesiRow, 1, 1, 7).getValues()[0]);
  const effectiveMeteranAwal = Math.round(computeEffectiveMeteranAwal_(rawSesi, cfg, omsetCount));

  const fileName = 'BUKA_' + cabang.replace(/\s+/g, '_') + '_' + rawSesi.tanggalSesi + '_' + Utilities.formatDate(new Date(), TIMEZONE, 'HHmmss') + '.jpg';
  const fileId = savePhotoToDrive_(cabang, fileName, payload.fotoBase64, payload.mimeType || 'image/jpeg');
  const nowStr = getNowStr_();

  shSesi.getRange(sesiRow, 2, 1, 6).setValues([[
    "'" + rawSesi.tanggalSesi,
    effectiveMeteranAwal,
    'SUDAH',
    "'" + nowStr,
    fileId,
    "'" + nowStr
  ]]);
  shSesi.getRange(sesiRow, 3).setNumberFormat('#,##0');

  return {
    ok: true,
    message: 'Foto meteran buka toko berhasil disimpan.',
    fileId: fileId,
    sesiAktif: {
      namaDepot: cabang,
      tanggalSesi: rawSesi.tanggalSesi,
      meteranAwal: effectiveMeteranAwal,
      statusBuka: 'SUDAH',
      waktuBuka: nowStr,
      idFotoAwal: fileId,
      updatedAt: nowStr
    }
  };
}

function handleTutupBuku_(user, payload) {
  const cabang = user.role === 'OWNER' ? String(payload.cabang || '').trim() : user.cabang;
  if (BRANCHES.indexOf(cabang) === -1) {
    return { ok: false, error: 'Cabang tidak valid.' };
  }

  const meteranAkhirRaw = parseNumberID_(payload.meteranAkhir);
  if (isNaN(meteranAkhirRaw) || payload.meteranAkhir === '' || payload.meteranAkhir === null || payload.meteranAkhir === undefined) {
    return { ok: false, error: 'Angka Meteran Akhir (Liter) wajib diisi.' };
  }
  const meteranAkhir = Math.round(meteranAkhirRaw);
  if (!payload.fotoBase64) {
    return { ok: false, error: 'Foto meteran tutup buku wajib diambil dari kamera.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSesi = getOrCreateSheet_(ss, SHEET_NAMES.SESI_AKTIF);
  const shOmset = getOrCreateSheet_(ss, SHEET_NAMES.OMSET);
  const settingsMap = readBranchSettingsMap_();
  const cfg = settingsMap[cabang] || defaultBranchSetting_(cabang);
  const omsetCount = countOmsetForBranch_(cabang);

  const sesiRow = findOrCreateSesiRow_(shSesi, cabang);
  const rawSesi = rowToSesiObj_(shSesi.getRange(sesiRow, 1, 1, 7).getValues()[0]);
  const meteranAwal = Math.round(computeEffectiveMeteranAwal_(rawSesi, cfg, omsetCount));

  if (meteranAkhir < meteranAwal) {
    return {
      ok: false,
      error: 'Meteran Akhir (' + meteranAkhir + ' L) tidak boleh lebih kecil dari Meteran Awal (' + meteranAwal + ' L).'
    };
  }

  const tanggalSesi = rawSesi.tanggalSesi;
  const literKeluar = Math.round(meteranAkhir - meteranAwal);
  const pembagiLiter = Number(cfg.pembagiLiter) > 0 ? Number(cfg.pembagiLiter) : 20;
  const qtyMeteran = Math.round(literKeluar / pembagiLiter);

  // Hitung QTY INPUT dari TRANSAKSI sesi aktif cabang ini
  const allTrx = readAllTransaksi_();
  let qtyInput = 0;
  let uangKotor = 0;
  allTrx.forEach(function (t) {
    if (t.namaDepot === cabang && t.tanggalSesi === tanggalSesi) {
      qtyInput += t.qtyGalon;
      uangKotor += t.totalKotor;
    }
  });

  const selisih = qtyInput - qtyMeteran;
  let status = 'SINKRON';
  if (selisih < 0) status = 'MINUS ' + selisih;
  else if (selisih > 0) status = 'LEBIH +' + selisih;

  const alasan = String(payload.alasan || '').trim();
  const tarifBos = Number(cfg.tarifBos) || 3000;
  const uangMakan = Number(cfg.uangMakan) || 0;

  // ATURAN WAJIB: Setoran Bos selalu mengacu ke QTY METERAN
  const jumlah = qtyMeteran * tarifBos;
  const total = jumlah - uangMakan;

  // Simpan foto akhir ke Drive
  const fileName = 'TUTUP_' + cabang.replace(/\s+/g, '_') + '_' + tanggalSesi + '_' + Utilities.formatDate(new Date(), TIMEZONE, 'HHmmss') + '.jpg';
  const idFotoAkhir = savePhotoToDrive_(cabang, fileName, payload.fotoBase64, payload.mimeType || 'image/jpeg');
  const idFotoAwal = rawSesi.idFotoAwal || '';

  // Tulis baris baru ke OMSET DEPOT (minimal baris 16)
  const nextRow = Math.max(shOmset.getLastRow() + 1, OMSET_DATA_START_ROW);
  shOmset.getRange(nextRow, 1, 1, 16).setValues([[
    "'" + tanggalSesi,
    cabang,
    meteranAwal,
    meteranAkhir,
    literKeluar,
    qtyInput,
    qtyMeteran,
    selisih,
    status,
    alasan,
    tarifBos,
    jumlah,
    uangMakan,
    total,
    idFotoAwal,
    idFotoAkhir
  ]]);
  shOmset.getRange(nextRow, 3, 1, 2).setNumberFormat('#,##0');
  shOmset.getRange(nextRow, 11, 1, 4).setNumberFormat('Rp#,##0');

  // Auto-Open Sesi Besok (+1 hari dari tanggalSesi yang baru ditutup)
  const nextDate = addDaysYMD_(tanggalSesi, 1);
  const nowStr = getNowStr_();
  shSesi.getRange(sesiRow, 2, 1, 6).setValues([[
    "'" + nextDate,
    meteranAkhir,
    'BELUM',
    '',
    '',
    "'" + nowStr
  ]]);
  shSesi.getRange(sesiRow, 3).setNumberFormat('#,##0');

  // Ambil daftar pengeluaran tanggal sesi tersebut untuk PDF & uang fisik disetor
  const pengeluaranHariIni = readAllPengeluaran_().filter(function (p) {
    return p.namaDepot === cabang && p.tanggal === tanggalSesi;
  });
  let pengeluaranHariIniTotal = 0;
  pengeluaranHariIni.forEach(function (p) {
    pengeluaranHariIniTotal += p.nominal;
  });

  return {
    ok: true,
    message: 'Tutup buku ' + cabang + ' (' + tanggalSesi + ') berhasil! Sesi aktif otomatis pindah ke ' + nextDate + '.',
    rekap: {
      tanggal: tanggalSesi,
      namaDepot: cabang,
      pj: user.namaPj,
      meteranAwal: meteranAwal,
      meteranAkhir: meteranAkhir,
      literKeluar: literKeluar,
      pembagiLiter: pembagiLiter,
      qtyInput: qtyInput,
      qtyMeteran: qtyMeteran,
      selisih: selisih,
      status: status,
      alasan: alasan,
      hargaBos: tarifBos,
      jumlah: jumlah,
      uangMakan: uangMakan,
      total: total,
      pengeluaranHariIniTotal: pengeluaranHariIniTotal,
      setoranFisik: total - pengeluaranHariIniTotal,
      uangKotor: uangKotor,
      idFotoAwal: idFotoAwal,
      idFotoAkhir: idFotoAkhir,
      noWaBos: cfg.noWaBos || '628000000000',
      pengeluaranHariIni: pengeluaranHariIni
    },
    sesiBaru: {
      namaDepot: cabang,
      tanggalSesi: nextDate,
      meteranAwal: meteranAkhir,
      statusBuka: 'BELUM',
      waktuBuka: '',
      idFotoAwal: ''
    }
  };
}

function handleSimpanPengeluaran_(user, payload) {
  let cabang = user.cabang;
  if (user.role === 'OWNER') {
    cabang = String(payload.cabang || 'PUSAT').trim();
    if (cabang !== 'PUSAT' && BRANCHES.indexOf(cabang) === -1) {
      return { ok: false, error: 'Cabang pengeluaran tidak valid.' };
    }
  }
  const nominal = Math.round(parseNumberID_(payload.nominal));
  const keterangan = String(payload.keterangan || '').trim();
  if (!nominal || nominal <= 0) {
    return { ok: false, error: 'Nominal pengeluaran harus lebih dari 0.' };
  }
  if (!keterangan) {
    return { ok: false, error: 'Keterangan pengeluaran wajib diisi.' };
  }

  let tanggal = getTodayYMD_();
  if (user.role === 'OWNER' && payload.tanggal) {
    tanggal = formatDateYMD_(payload.tanggal) || tanggal;
  } else if (user.role !== 'OWNER') {
    const sesiMap = readSesiAktifMap_();
    if (sesiMap[cabang] && sesiMap[cabang].tanggalSesi) {
      tanggal = sesiMap[cabang].tanggalSesi;
    }
  }

  const idKas = 'KAS-' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shPeng = getOrCreateSheet_(ss, SHEET_NAMES.PENGELUARAN);
  const nextRow = Math.max(shPeng.getLastRow() + 1, 2);
  shPeng.getRange(nextRow, 1, 1, 6).setValues([[
    idKas,
    "'" + tanggal,
    cabang,
    user.namaPj,
    keterangan,
    nominal
  ]]);
  shPeng.getRange(nextRow, 6).setNumberFormat('Rp#,##0');

  return {
    ok: true,
    message: 'Pengeluaran Rp' + nominal.toLocaleString('id-ID') + ' berhasil disimpan.',
    pengeluaran: {
      idKas: idKas,
      tanggal: tanggal,
      namaDepot: cabang,
      diinputOleh: user.namaPj,
      keterangan: keterangan,
      nominal: nominal
    }
  };
}

function handleHapusPengeluaran_(user, payload) {
  const idKas = String(payload.idKas || '').trim();
  if (!idKas) return { ok: false, error: 'ID pengeluaran kosong.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shPeng = ss.getSheetByName(SHEET_NAMES.PENGELUARAN);
  if (!shPeng || shPeng.getLastRow() < 2) {
    return { ok: false, error: 'Data pengeluaran tidak ditemukan.' };
  }
  const values = shPeng.getRange(2, 1, shPeng.getLastRow() - 1, 6).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === idKas) {
      const rowCabang = String(values[i][2]);
      if (user.role !== 'OWNER' && rowCabang !== user.cabang) {
        return { ok: false, error: 'Tidak punya akses menghapus data cabang lain.' };
      }
      shPeng.deleteRow(i + 2);
      return { ok: true, message: 'Pengeluaran berhasil dihapus.' };
    }
  }
  return { ok: false, error: 'Data pengeluaran tidak ditemukan.' };
}

function handleSimpanStokTangki_(user, payload) {
  const cabang = user.role === 'OWNER' ? String(payload.cabang || '').trim() : user.cabang;
  if (BRANCHES.indexOf(cabang) === -1) {
    return { ok: false, error: 'Cabang tujuan air tangki tidak valid.' };
  }
  const rawVol = parseNumberID_(payload.volume);
  const satuan = String(payload.satuan || 'M3').toUpperCase();
  if (isNaN(rawVol) || rawVol <= 0) {
    return { ok: false, error: 'Volume air tangki harus lebih dari 0.' };
  }
  const volumeLiter = satuan === 'M3' ? Math.round(rawVol * 1000) : Math.round(rawVol);
  const catatan = String(payload.catatan || '').trim() || ('Pengisian air tangki (' + rawVol + ' ' + (satuan === 'M3' ? 'm³' : 'L') + ')');

  let tanggal = getTodayYMD_();
  if (payload.tanggal) {
    tanggal = formatDateYMD_(payload.tanggal) || tanggal;
  } else if (user.role !== 'OWNER') {
    const sesiMap = readSesiAktifMap_();
    if (sesiMap[cabang] && sesiMap[cabang].tanggalSesi) {
      tanggal = sesiMap[cabang].tanggalSesi;
    }
  }

  const idStok = 'STK-' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shStok = getOrCreateSheet_(ss, SHEET_NAMES.STOK_TANGKI);
  const nextRow = Math.max(shStok.getLastRow() + 1, 2);
  shStok.getRange(nextRow, 1, 1, 6).setValues([[
    idStok,
    "'" + tanggal,
    cabang,
    user.namaPj,
    volumeLiter,
    catatan
  ]]);
  shStok.getRange(nextRow, 5).setNumberFormat('#,##0');

  return {
    ok: true,
    message: 'Stok air tangki +' + volumeLiter.toLocaleString('id-ID') + ' L untuk ' + cabang + ' berhasil dicatat.',
    stok: {
      idStok: idStok,
      tanggal: tanggal,
      namaDepot: cabang,
      diinputOleh: user.namaPj,
      volumeLiter: volumeLiter,
      catatan: catatan
    }
  };
}

function handleUpdateSetting_(user, payload) {
  if (user.role !== 'OWNER') {
    return { ok: false, error: 'Hanya Owner (Bos) yang dapat mengubah setting cabang.' };
  }
  const cabang = String(payload.cabang || '').trim();
  if (BRANCHES.indexOf(cabang) === -1) {
    return { ok: false, error: 'Cabang tidak valid.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shSet = getOrCreateSheet_(ss, SHEET_NAMES.SETTING);
  const values = shSet.getRange(2, 1, 3, 8).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === cabang) {
      const rowNum = i + 2;
      const updated = [
        cabang,
        payload.tarifBos !== undefined ? parseNumberID_(payload.tarifBos) : values[i][1],
        payload.pembagiLiter !== undefined ? parseNumberID_(payload.pembagiLiter) : values[i][2],
        payload.uangMakan !== undefined ? parseNumberID_(payload.uangMakan) : values[i][3],
        payload.kapasitasTorenL !== undefined ? parseNumberID_(payload.kapasitasTorenL) : values[i][4],
        payload.stokAwalTorenL !== undefined ? parseNumberID_(payload.stokAwalTorenL) : values[i][5],
        payload.meteranAwalMulai !== undefined ? Math.round(parseNumberID_(payload.meteranAwalMulai)) : values[i][6],
        payload.noWaBos !== undefined ? "'" + String(payload.noWaBos).trim() : "'" + String(values[i][7])
      ];
      shSet.getRange(rowNum, 1, 1, 8).setValues([updated]);
      shSet.getRange(rowNum, 7).setNumberFormat('#,##0');
      return { ok: true, message: 'Setting cabang ' + cabang + ' berhasil diperbarui.' };
    }
  }
  return { ok: false, error: 'Baris setting untuk cabang ' + cabang + ' tidak ditemukan.' };
}

// =========================================================================
// 6. GOOGLE DRIVE HELPER
// =========================================================================

function getOrCreateDriveFolder_(name) {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('FOLDER_ID');
  if (savedId) {
    try {
      const f = DriveApp.getFolderById(savedId);
      if (!f.isTrashed()) return f;
    } catch (e) {
      // Abaikan dan cari berdasarkan nama
    }
  }
  const it = DriveApp.getFoldersByName(name);
  if (it.hasNext()) {
    return it.next();
  }
  return DriveApp.createFolder(name);
}

function getOrCreateSubfolder_(parentFolder, subName) {
  const it = parentFolder.getFoldersByName(subName);
  if (it.hasNext()) return it.next();
  const created = parentFolder.createFolder(subName);
  try {
    created.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    Logger.log('Peringatan setSharing subfolder: ' + e.message);
  }
  return created;
}

function savePhotoToDrive_(cabang, fileName, base64Data, mimeType) {
  const rootFolder = getOrCreateDriveFolder_(DRIVE_FOLDER_NAME);
  PropertiesService.getScriptProperties().setProperty('FOLDER_ID', rootFolder.getId());
  const branchFolder = getOrCreateSubfolder_(rootFolder, cabang);

  let cleanBase64 = String(base64Data || '').trim();
  const commaIdx = cleanBase64.indexOf(',');
  if (cleanBase64.indexOf('data:') === 0 && commaIdx !== -1) {
    cleanBase64 = cleanBase64.slice(commaIdx + 1);
  }

  const bytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName);
  const file = branchFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    Logger.log('Peringatan setSharing file foto: ' + err.message);
  }
  return file.getId();
}

// =========================================================================
// 7. DATA READERS & HELPERS
// =========================================================================

function getOrCreateSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function defaultBranchSetting_(cabang) {
  return {
    namaDepot: cabang,
    tarifBos: 3000,
    pembagiLiter: cabang === 'Gedong Air' ? 21 : 20,
    uangMakan: cabang === 'Gedong Air' ? 25000 : 20000,
    kapasitasTorenL: 5000,
    stokAwalTorenL: 5000,
    meteranAwalMulai: 0,
    noWaBos: '628000000000'
  };
}

function readBranchSettingsMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.SETTING);
  const map = {};
  BRANCHES.forEach(function (b) { map[b] = defaultBranchSetting_(b); });
  if (!sh) return map;

  const rows = sh.getRange(2, 1, 5, 8).getValues();
  rows.forEach(function (r) {
    const nama = String(r[0] || '').trim();
    if (!nama || nama === 'USERNAME') return;
    if (BRANCHES.indexOf(nama) === -1) return;
    map[nama] = {
      namaDepot: nama,
      tarifBos: Number(parseNumberID_(r[1])) || 3000,
      pembagiLiter: Number(parseNumberID_(r[2])) || 20,
      uangMakan: Number(parseNumberID_(r[3])) || 0,
      kapasitasTorenL: Number(parseNumberID_(r[4])) || 5000,
      stokAwalTorenL: Number(parseNumberID_(r[5])) || 0,
      meteranAwalMulai: Number(parseNumberID_(r[6])) || 0,
      noWaBos: String(r[7] || '628000000000').replace(/^'/, '').trim()
    };
  });
  return map;
}

function readUsers_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.SETTING);
  if (!sh) return [];
  const lastRow = Math.max(sh.getLastRow(), 11);
  // Cari baris header 'USERNAME' secara dinamis (default baris 7)
  const colA = sh.getRange(1, 1, lastRow, 1).getValues();
  let headerIdx = -1;
  for (let i = 0; i < colA.length; i++) {
    if (String(colA[i][0]).trim().toUpperCase() === 'USERNAME') {
      headerIdx = i + 1;
      break;
    }
  }
  if (headerIdx === -1) headerIdx = 7;

  const numRows = lastRow - headerIdx;
  if (numRows <= 0) return [];
  const rows = sh.getRange(headerIdx + 1, 1, numRows, 5).getValues();
  const users = [];
  for (let i = 0; i < rows.length; i++) {
    const uname = String(rows[i][0] || '').trim();
    if (!uname || uname.toUpperCase() === 'KUNCI_SISTEM') break;
    users.push({
      username: uname,
      password: String(rows[i][1] || '').trim(),
      namaPj: String(rows[i][2] || uname).trim(),
      role: String(rows[i][3] || 'KARYAWAN').trim().toUpperCase(),
      cabang: String(rows[i][4] || '').trim()
    });
  }
  return users;
}

function readSesiAktifMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.SESI_AKTIF);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
  rows.forEach(function (r) {
    const obj = rowToSesiObj_(r);
    if (obj.namaDepot) map[obj.namaDepot] = obj;
  });
  return map;
}

function rowToSesiObj_(r) {
  return {
    namaDepot: String(r[0] || '').trim(),
    tanggalSesi: formatDateYMD_(r[1]) || getTodayYMD_(),
    meteranAwal: Number(parseNumberID_(r[2])) || 0,
    statusBuka: String(r[3] || 'BELUM').trim().toUpperCase(),
    waktuBuka: String(r[4] || '').replace(/^'/, ''),
    idFotoAwal: String(r[5] || '').trim(),
    updatedAt: String(r[6] || '').replace(/^'/, '')
  };
}

function findOrCreateSesiRow_(shSesi, cabang) {
  const lastRow = shSesi.getLastRow();
  if (lastRow >= 2) {
    const names = shSesi.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < names.length; i++) {
      if (String(names[i][0]).trim() === cabang) return i + 2;
    }
  }
  const newRow = Math.max(lastRow + 1, 2);
  shSesi.getRange(newRow, 1, 1, 7).setValues([[
    cabang, "'" + getTodayYMD_(), 0, 'BELUM', '', '', "'" + getNowStr_()
  ]]);
  return newRow;
}

function migrateMeteranHeadersToLiter_(ss) {
  try {
    const shOmset = ss.getSheetByName(SHEET_NAMES.OMSET);
    if (shOmset && String(shOmset.getRange('C15').getValue()).trim() === 'METERAN AWAL (m3)') {
      shOmset.getRange('C15:D15').setValues([['METERAN AWAL (L)', 'METERAN AKHIR (L)']]);
      shOmset.getRange('C16:D1000').setNumberFormat('#,##0');
      const shSesi = ss.getSheetByName(SHEET_NAMES.SESI_AKTIF);
      if (shSesi) shSesi.getRange('C2:C10').setNumberFormat('#,##0');
      const shSet = ss.getSheetByName(SHEET_NAMES.SETTING);
      if (shSet) shSet.getRange('G2:G4').setNumberFormat('#,##0');
    }
  } catch (e) {
    Logger.log('Peringatan migrasi header Liter: ' + e.message);
  }
}

function computeEffectiveMeteranAwal_(sesi, cfg, omsetCount) {
  // Jika cabang belum pernah tutup buku sama sekali, gunakan METERAN_AWAL_MULAI dari tab SETTING
  if (omsetCount === 0 && cfg && cfg.meteranAwalMulai !== undefined) {
    const mulai = Number(cfg.meteranAwalMulai);
    if (!isNaN(mulai)) return Math.round(mulai);
  }
  return Math.round(Number(sesi.meteranAwal) || 0);
}

function countOmsetForBranch_(cabang) {
  const all = readAllOmset_();
  let c = 0;
  for (let i = 0; i < all.length; i++) {
    if (all[i].namaDepot === cabang) c++;
  }
  return c;
}

function readAllOmset_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.OMSET);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < OMSET_DATA_START_ROW) return [];
  const rows = sh.getRange(OMSET_DATA_START_ROW, 1, lastRow - OMSET_DATA_START_ROW + 1, 16).getValues();
  const list = [];
  rows.forEach(function (r) {
    const nama = String(r[1] || '').trim();
    if (!nama) return;
    list.push({
      tanggal: formatDateYMD_(r[0]),
      namaDepot: nama,
      meteranAwal: Number(parseNumberID_(r[2])) || 0,
      meteranAkhir: Number(parseNumberID_(r[3])) || 0,
      literKeluar: Number(parseNumberID_(r[4])) || 0,
      qtyInput: Number(parseNumberID_(r[5])) || 0,
      qtyMeteran: Number(parseNumberID_(r[6])) || 0,
      selisih: Number(parseNumberID_(r[7])) || 0,
      status: String(r[8] || '').trim(),
      alasan: String(r[9] || '').trim(),
      hargaBos: Number(parseNumberID_(r[10])) || 0,
      jumlah: Number(parseNumberID_(r[11])) || 0,
      uangMakan: Number(parseNumberID_(r[12])) || 0,
      total: Number(parseNumberID_(r[13])) || 0,
      idFotoAwal: String(r[14] || '').trim(),
      idFotoAkhir: String(r[15] || '').trim()
    });
  });
  return list;
}

function readAllTransaksi_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.TRANSAKSI);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
  const list = [];
  rows.forEach(function (r) {
    if (!r[0]) return;
    list.push({
      idTrx: String(r[0]),
      waktuInput: String(r[1] || '').replace(/^'/, ''),
      tanggalSesi: formatDateYMD_(r[2]),
      namaDepot: String(r[3] || '').trim(),
      pj: String(r[4] || '').trim(),
      qtyGalon: Number(parseNumberID_(r[5])) || 0,
      hargaJual: Number(parseNumberID_(r[6])) || 0,
      totalKotor: Number(parseNumberID_(r[7])) || 0
    });
  });
  return list;
}

function readAllPengeluaran_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.PENGELUARAN);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  const list = [];
  rows.forEach(function (r) {
    if (!r[0]) return;
    list.push({
      idKas: String(r[0]),
      tanggal: formatDateYMD_(r[1]),
      namaDepot: String(r[2] || '').trim(),
      diinputOleh: String(r[3] || '').trim(),
      keterangan: String(r[4] || '').trim(),
      nominal: Number(parseNumberID_(r[5])) || 0
    });
  });
  return list;
}

function readAllStokTangki_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.STOK_TANGKI);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  const list = [];
  rows.forEach(function (r) {
    if (!r[0]) return;
    list.push({
      idStok: String(r[0]),
      tanggal: formatDateYMD_(r[1]),
      namaDepot: String(r[2] || '').trim(),
      diinputOleh: String(r[3] || '').trim(),
      volumeLiter: Number(parseNumberID_(r[4])) || 0,
      catatan: String(r[5] || '').trim()
    });
  });
  return list;
}

// =========================================================================
// 8. DATE & NUMBER UTILITIES
// =========================================================================

function getTodayYMD_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function getNowStr_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function formatDateYMD_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  const s = String(val).replace(/^'/, '').trim();
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) {
    return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  }
  const m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m2) {
    return m2[3] + '-' + ('0' + m2[2]).slice(-2) + '-' + ('0' + m2[1]).slice(-2);
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
  }
  return s;
}

function addDaysYMD_(ymd, days) {
  const m = String(ymd || getTodayYMD_()).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return getTodayYMD_();
  const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + Number(days)));
  const y = dt.getUTCFullYear();
  const mo = ('0' + (dt.getUTCMonth() + 1)).slice(-2);
  const da = ('0' + dt.getUTCDate()).slice(-2);
  return y + '-' + mo + '-' + da;
}

function parseNumberID_(val) {
  if (typeof val === 'number') return val;
  if (val === null || val === undefined) return NaN;
  let s = String(val).trim();
  if (!s) return NaN;
  s = s.replace(/rp/gi, '').replace(/\s+/g, '');
  // Jika ada titik DAN koma, anggap titik = ribuan, koma = desimal
  if (s.indexOf('.') !== -1 && s.indexOf(',') !== -1) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (s.indexOf(',') !== -1) {
    s = s.replace(',', '.');
  }
  return parseFloat(s);
}
