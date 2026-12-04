/*******************************************
 * KUCING STORIA LABS – SIMPAN PINJAM v1.0 (CLEAN)
 * Koperasi Simpan Pinjam – Tipe A
 * Fitur: Auto Sheet, Dashboard, Anggota, Pinjaman,
 *        Angsuran, Simpanan, Aktivitas, Tunggakan (Cache + Trigger)
 *******************************************/

const SH_ANGGOTA   = 'ANGGOTA';
const SH_PINJAMAN  = 'PINJAMAN';
const SH_ANGSURAN  = 'ANGSURAN';
const SH_SIMPANAN  = 'SIMPANAN';
const SH_USERS     = 'USERS';
const SH_LOG       = 'LOG';

/** === TRIGGER TUNGGAKAN === */
const TRIGGER_FUNC_TUNGGAKAN = 'runDailyTunggakanJob_';
const PROP_TUNGGAKAN_JSON = 'TUNGGAKAN_MAP_JSON';
const PROP_TUNGGAKAN_LAST = 'TUNGGAKAN_LAST_RUN';

/**
 * Web App Entry
 */
function doGet(e) {
  setupKoperasi_();
  return HtmlService.createHtmlOutput(INDEX_HTML)
    .setTitle('KSL – Simpan Pinjam')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper include (kalau nanti mau pecah HTML)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Auto setup semua sheet jika belum ada
 */
function setupKoperasi_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // === 1. Sheet Anggota ===
  let shA = ss.getSheetByName(SH_ANGGOTA);
  if (!shA) {
    shA = ss.insertSheet(SH_ANGGOTA);
    shA.getRange(1, 1, 1, 7).setValues([[
      'ID','Nama','HP','Alamat','TglDaftar','Status','Catatan'
    ]]);
    shA.setFrozenRows(1);
  }

  // === 2. Sheet Pinjaman ===
  let shP = ss.getSheetByName(SH_PINJAMAN);
  if (!shP) {
    shP = ss.insertSheet(SH_PINJAMAN);
    shP.getRange(1, 1, 1, 10).setValues([[
      'ID Pinjaman',
      'ID Anggota',
      'Tanggal',
      'Plafon',
      'Tenor',
      'Bunga',
      'MetodeBunga',
      'Jenis',
      'Status',
      'SisaPokok'
    ]]);
    shP.setFrozenRows(1);
  }

  // === 3. Sheet Angsuran ===
  let shAn = ss.getSheetByName(SH_ANGSURAN);
  if (!shAn) {
    shAn = ss.insertSheet(SH_ANGSURAN);
    shAn.getRange(1, 1, 1, 7).setValues([[
      'ID Pinjaman','Tanggal','Pokok','Bunga','Denda','Total','SisaPokok'
    ]]);
    shAn.setFrozenRows(1);
  }

  // === 4. Sheet Simpanan ===
  let shS = ss.getSheetByName(SH_SIMPANAN);
  if (!shS) {
    shS = ss.insertSheet(SH_SIMPANAN);
    shS.getRange(1, 1, 1, 5).setValues([[
      'ID Anggota','Tanggal','Wajib','Sukarela','Total'
    ]]);
    shS.setFrozenRows(1);
  }

  // === 5. Sheet Users ===
  let shU = ss.getSheetByName(SH_USERS);
  if (!shU) {
    shU = ss.insertSheet(SH_USERS);
    shU.getRange(1, 1, 1, 3).setValues([[
      'Username','PasswordHash','Role'
    ]]);
    shU.setFrozenRows(1);
    const hashAdmin = hashPassword_('admin');
    shU.appendRow(['admin', hashAdmin, 'ADMIN']);
  }

  // === 6. Sheet Log ===
  let shL = ss.getSheetByName(SH_LOG);
  if (!shL) {
    shL = ss.insertSheet(SH_LOG);
    shL.getRange(1, 1, 1, 4).setValues([[
      'Waktu','User','Aksi','Detail'
    ]]);
    shL.setFrozenRows(1);
  }
}

/**
 * Hash password (SHA-256 → hex string)
 */
function hashPassword_(plain) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    plain
  );
  return raw
    .map(function(b) {
      const v = (b & 0xFF).toString(16);
      return v.length === 1 ? '0' + v : v;
    })
    .join('');
}

/**
 * Utility: tulis log sederhana
 */
function logAction_(user, aksi, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SH_LOG);
    if (!sh) return;
    sh.appendRow([
      new Date(),
      user || 'WEBAPP',
      aksi || '',
      detail || ''
    ]);
  } catch (err) {}
}

/** JSON helpers (biar ga pernah null) */
function safeJson_(obj) {
  try { return JSON.stringify(obj || []); } catch(e){ return '[]'; }
}

/**
 * Utility: ambil data sheet sebagai array objek
 */
function getSheetDataAsObjects_(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const header = values[0];
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.join('') === '') continue;
    const obj = {};
    header.forEach(function(h, idx) {
      obj[String(h)] = row[idx];
    });
    out.push(obj);
  }
  return out;
}

/** Ambil objects dari sheet by name */
function getObjectsBySheetName_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  return getSheetDataAsObjects_(sh);
}

/**
 * Utility: cari nomor baris berdasarkan ID di kolom 1
 */
function findRowById_(sh, id) {
  if (!id) return -1;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return -1;
  const range = sh.getRange(2, 1, lastRow - 1, 1);
  const values = range.getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      return i + 2;
    }
  }
  return -1;
}

function parseIsoDate_(val, defaultDate) {
  if (!val) return defaultDate || new Date();

  // jika sudah Date
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? (defaultDate || new Date()) : val;
  }

  val = String(val).trim();

  // format ISO "YYYY-MM-DD"
  var parts = val.split('-');
  if (parts.length === 3) {
    var y = Number(parts[0]);
    var m = Number(parts[1]) - 1;
    var d = Number(parts[2]);
    var dt = new Date(y, m, d);
    if (!isNaN(dt.getTime())) return dt;
  }

  // fallback parse
  var dt2 = new Date(val);
  if (!isNaN(dt2.getTime())) return dt2;

  return defaultDate || new Date();
}


/**
 * Utility: generate ID running (prefix + 4 digit)
 */
function generateRunningId_(prefix, sh, colIndex) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return prefix + '-0001';

  const range = sh.getRange(2, colIndex, lastRow - 1, 1);
  const values = range.getValues();
  let maxNum = 0;

  values.forEach(function(r) {
    const val = String(r[0] || '');
    if (val.indexOf(prefix + '-') === 0) {
      const numStr = val.split('-')[1] || '';
      const num = parseInt(numStr, 10);
      if (!isNaN(num) && num > maxNum) maxNum = num;
    }
  });

  const next = maxNum + 1;
  const padded = ('0000' + next).slice(-4);
  return prefix + '-' + padded;
}

/** Ambil index kolom (1-based) dari nama header */
function colByHeader_(sh, headerName) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(h => String(h || '').trim());
  const idx0 = headers.indexOf(String(headerName).trim());
  return (idx0 >= 0) ? (idx0 + 1) : -1;
}

/** Pastikan header PINJAMAN punya MetodeBunga (migrasi aman) */
function ensurePinjamanHeader_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_PINJAMAN);
  if (!sh) return;

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (!headers.includes('MetodeBunga')) {
    sh.insertColumnAfter(6); // setelah Bunga
    sh.getRange(1, 7).setValue('MetodeBunga');
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 7, sh.getLastRow() - 1, 1).setValue('FLAT');
    }
  }
}

/** Pastikan header ANGSURAN sesuai */
function ensureAngsuranHeader_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SH_ANGSURAN);
  if (!sh) sh = ss.insertSheet(SH_ANGSURAN);

  const headerNeed = ['ID Pinjaman','Tanggal','Pokok','Bunga','Denda','Total','SisaPokok'];

  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, headerNeed.length).setValues([headerNeed]);
    sh.setFrozenRows(1);
    return;
  }

  const cur = sh.getRange(1, 1, 1, headerNeed.length).getValues()[0].map(String);
  const same = headerNeed.every((h, i) => String(cur[i] || '') === h);
  if (!same) {
    sh.getRange(1, 1, 1, headerNeed.length).setValues([headerNeed]);
    sh.setFrozenRows(1);
  }
}

/**
 * Dashboard data
 */
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shA = ss.getSheetByName(SH_ANGGOTA);
  const shP = ss.getSheetByName(SH_PINJAMAN);
  const shS = ss.getSheetByName(SH_SIMPANAN);

  let totalAnggota = 0;
  let totalPinjamanAktif = 0;
  let totalOutstanding = 0;
  let totalSimpanan = 0;

  if (shA && shA.getLastRow() > 1) totalAnggota = shA.getLastRow() - 1;

  if (shP && shP.getLastRow() > 1) {
    const values = shP.getDataRange().getValues();
    const headers = values[0].map(h => String(h || '').trim());
    const idxStatus = headers.indexOf('Status');
    const idxSisa   = headers.indexOf('SisaPokok');

    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const status = String(row[idxStatus] || '').trim();
      const sisa   = Number(row[idxSisa] || 0) || 0;
      if (status === 'AKTIF') totalPinjamanAktif++;
      totalOutstanding += sisa;
    }
  }

  if (shS && shS.getLastRow() > 1) {
    const dataS = shS.getRange(2, 1, shS.getLastRow() - 1, 5).getValues();
    dataS.forEach(r => totalSimpanan += Number(r[4] || 0));
  }

  return { totalAnggota, totalPinjamanAktif, totalOutstanding, totalSimpanan };
}

/** =========================
 * ANGGOTA
 * ========================= */
function getAnggotaForUi() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SH_ANGGOTA);
    if (!sh || sh.getLastRow() < 2) return [];
    return getSheetDataAsObjects_(sh);
  } catch (err) {
    return [];
  }
}

function saveAnggota(anggota) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_ANGGOTA);
  if (!sh) throw new Error('Sheet ANGGOTA tidak ditemukan.');

  const id        = anggota.id || anggota.ID || '';
  const nama      = anggota.nama || anggota.Nama || '';
  const hp        = anggota.hp || anggota.HP || '';
  const alamat    = anggota.alamat || anggota.Alamat || '';
  const tglRaw    = anggota.tglDaftar || anggota.TglDaftar || '';
  const tglDaftar = parseIsoDate_(tglRaw, new Date());
  const status    = anggota.status || anggota.Status || 'AKTIF';
  const catatan   = anggota.catatan || anggota.Catatan || '';

  if (!nama) return { success: false, message: 'Nama anggota wajib diisi.' };

  let finalId = id;
  if (!finalId) {
    finalId = generateRunningId_('AG', sh, 1);
    sh.appendRow([ finalId, nama, hp, alamat, tglDaftar, status, catatan ]);
    logAction_('WEBAPP', 'ADD_ANGGOTA', finalId + ' – ' + nama);
  } else {
    const row = findRowById_(sh, finalId);
    if (row === -1) return { success: false, message: 'ID anggota tidak ditemukan.' };
    sh.getRange(row, 2, 1, 6).setValues([[ nama, hp, alamat, tglDaftar, status, catatan ]]);
    logAction_('WEBAPP', 'EDIT_ANGGOTA', finalId + ' – ' + nama);
  }

  return { success: true, message: 'Data anggota berhasil disimpan.', id: finalId };
}

function deleteAnggota(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_ANGGOTA);
  if (!sh) throw new Error('Sheet ANGGOTA tidak ditemukan.');

  const row = findRowById_(sh, id);
  if (row === -1) return { success: false, message: 'ID anggota tidak ditemukan.' };

  sh.deleteRow(row);
  logAction_('WEBAPP', 'DELETE_ANGGOTA', id);
  return { success: true, message: 'Anggota berhasil dihapus.' };
}

/** =========================
 * PINJAMAN
 * ========================= */
function getPinjamanForUi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_PINJAMAN);
  if (!sh || sh.getLastRow() < 2) return [];
  return getSheetDataAsObjects_(sh);
}

function savePinjaman(pinj) {
  ensurePinjamanHeader_();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_PINJAMAN);
  if (!sh) throw new Error('Sheet PINJAMAN tidak ditemukan.');

  const idPinjaman = String(pinj.idPinjaman || pinj['ID Pinjaman'] || '').trim();
  const idAnggota  = String(pinj.idAnggota  || pinj['ID Anggota']  || '').trim();
  const tanggal    = parseIsoDate_(pinj.tanggal || pinj.Tanggal || '', new Date());

  const plafon   = Number(pinj.plafon || pinj.Plafon || 0);
  const tenor    = Number(pinj.tenor  || pinj.Tenor  || 0);
  const bunga    = Number(pinj.bunga  || pinj.Bunga  || 0);
  const metodeBunga = String(pinj.metodeBunga || pinj.MetodeBunga || 'FLAT').trim().toUpperCase();
  const jenis     = (pinj.jenis  || pinj.Jenis  || 'REGULER');
  const status    = (pinj.status || pinj.Status || 'AKTIF');
  const sisaPokok = Number(pinj.sisaPokok || pinj.SisaPokok || plafon || 0);

  if (!idAnggota) return { success:false, message:'ID Anggota wajib dipilih.' };
  if (!plafon || plafon <= 0) return { success:false, message:'Plafon pinjaman tidak valid.' };

  let finalId = idPinjaman;

  if (!finalId) {
    finalId = generateRunningId_('PIN', sh, 1);
    sh.appendRow([ finalId, idAnggota, tanggal, plafon, tenor, bunga, metodeBunga, jenis, status, sisaPokok ]);
    logAction_('WEBAPP', 'ADD_PINJAMAN', finalId + ' – ' + idAnggota);
  } else {
    const row = findRowById_(sh, finalId);
    if (row === -1) return { success:false, message:'ID pinjaman tidak ditemukan.' };
    sh.getRange(row, 2, 1, 9).setValues([[ idAnggota, tanggal, plafon, tenor, bunga, metodeBunga, jenis, status, sisaPokok ]]);
    logAction_('WEBAPP', 'EDIT_PINJAMAN', finalId + ' – ' + idAnggota);
  }

  return { success:true, message:'Data pinjaman berhasil disimpan.', idPinjaman: finalId };
}

function deletePinjaman(idPinjaman) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_PINJAMAN);
  if (!sh) throw new Error('Sheet PINJAMAN tidak ditemukan.');

  const row = findRowById_(sh, idPinjaman);
  if (row === -1) return { success: false, message: 'ID pinjaman tidak ditemukan.' };

  sh.deleteRow(row);
  logAction_('WEBAPP', 'DELETE_PINJAMAN', idPinjaman);
  return { success: true, message: 'Pinjaman berhasil dihapus.' };
}

/** =========================
 * ANGSURAN (update sisa pokok + status)
 * ========================= */
function updateStatusPinjamanOtomatis_(idPinjaman) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH_PINJAMAN);
  if (!sh) throw new Error('Sheet PINJAMAN tidak ditemukan');

  const colId    = colByHeader_(sh, 'ID Pinjaman');
  const colSisa  = colByHeader_(sh, 'SisaPokok');
  const colStatus= colByHeader_(sh, 'Status');

  if (colId < 0) throw new Error('Header "ID Pinjaman" tidak ditemukan');
  if (colSisa < 0) throw new Error('Header "SisaPokok" tidak ditemukan');
  if (colStatus < 0) throw new Error('Header "Status" tidak ditemukan');

  const last = sh.getLastRow();
  if (last < 2) return;

  const ids = sh.getRange(2, colId, last - 1, 1).getValues();
  const target = String(idPinjaman || '').trim();
  if (!target) return;

  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() !== target) continue;

    const row = i + 2;
    const sisa = Number(sh.getRange(row, colSisa).getValue() || 0) || 0;

    if (sisa <= 0) {
      sh.getRange(row, colSisa).setValue(0);
      sh.getRange(row, colStatus).setValue('LUNAS');
    } else {
      sh.getRange(row, colStatus).setValue('AKTIF');
    }
    return;
  }
}

function saveAngsuran(data) {
  ensureAngsuranHeader_();
  ensurePinjamanHeader_();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shA = ss.getSheetByName(SH_ANGSURAN);
  const shP = ss.getSheetByName(SH_PINJAMAN);
  if (!shA) throw new Error('Sheet ANGSURAN tidak ditemukan.');
  if (!shP) throw new Error('Sheet PINJAMAN tidak ditemukan.');

  const idPinjaman = String(data.idPinjaman || data['ID Pinjaman'] || '').trim();
  if (!idPinjaman) return { success:false, message:'ID Pinjaman wajib diisi.' };

  // cari baris pinjaman berdasarkan kolom header
  const colIdPin = colByHeader_(shP, 'ID Pinjaman');
  const colSisa  = colByHeader_(shP, 'SisaPokok');
  if (colIdPin < 0) throw new Error('Header "ID Pinjaman" tidak ditemukan di PINJAMAN');
  if (colSisa < 0) throw new Error('Header "SisaPokok" tidak ditemukan di PINJAMAN');

  const last = shP.getLastRow();
  if (last < 2) return { success:false, message:'Belum ada data PINJAMAN.' };

  const ids = shP.getRange(2, colIdPin, last - 1, 1).getValues();
  let rowPin = -1;
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === idPinjaman) {
      rowPin = i + 2;
      break;
    }
  }
  if (rowPin === -1) return { success:false, message:'ID Pinjaman tidak ditemukan.' };

  const sisaNow = Number(shP.getRange(rowPin, colSisa).getValue() || 0) || 0;

  const tgl   = parseIsoDate_(data.tanggal || data.Tanggal || '', new Date());
  const pokok = Number(data.pokok || data.Pokok || 0);
  const bunga = Number(data.bunga || data.Bunga || 0);
  const denda = Number(data.denda || data.Denda || 0);
  const total = Number(data.total || data.Total || (pokok + bunga + denda));

  if (pokok <= 0) return { success:false, message:'Pokok harus > 0.' };

  const sisaBaru = Math.max(0, sisaNow - pokok);

  shA.appendRow([ idPinjaman, tgl, pokok, bunga, denda, total, sisaBaru ]);
  shP.getRange(rowPin, colSisa).setValue(sisaBaru);

  updateStatusPinjamanOtomatis_(idPinjaman);

  logAction_('WEBAPP', 'ADD_ANGSURAN', idPinjaman + ' pokok=' + pokok + ' sisa=' + sisaBaru);
  return { success:true, message:'Angsuran berhasil disimpan.', sisaPokok:sisaBaru };
}

/** =========================
 * SIMPANAN
 * ========================= */
function saveSimpanan(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shS = ss.getSheetByName(SH_SIMPANAN);
  const shA = ss.getSheetByName(SH_ANGGOTA);
  if (!shS) throw new Error('Sheet SIMPANAN tidak ditemukan.');
  if (!shA) throw new Error('Sheet ANGGOTA tidak ditemukan.');

  const idAnggota = String(data.idAnggota || data['ID Anggota'] || data['ID Anggota '] || '').trim();
  if (!idAnggota) return { success:false, message:'ID Anggota wajib diisi.' };

  const rowAng = findRowById_(shA, idAnggota);
  if (rowAng === -1) return { success:false, message:'ID Anggota tidak ditemukan.' };

  const tgl = parseIsoDate_(data.tanggal || data.Tanggal || '', new Date());
  const wajib = Number(data.wajib || data.Wajib || 0);
  const sukarela = Number(data.sukarela || data.Sukarela || 0);
  const total = Number(data.total || data.Total || (wajib + sukarela));

  if (total <= 0) return { success:false, message:'Total simpanan harus > 0.' };

  shS.appendRow([ idAnggota, tgl, wajib, sukarela, total ]);
  logAction_('WEBAPP', 'ADD_SIMPANAN', idAnggota + ' total=' + total);

  return { success:true, message:'Simpanan berhasil disimpan.' };
}

/** =========================
 * JSON ENDPOINTS (frontend)
 * ========================= */
function getAnggotaJsonForUi()  { return safeJson_(getObjectsBySheetName_(SH_ANGGOTA)); }
function getPinjamanJsonForUi() { return safeJson_(getObjectsBySheetName_(SH_PINJAMAN)); }
function getAngsuranJsonForUi() { return safeJson_(getObjectsBySheetName_(SH_ANGSURAN)); }
function getSimpananJsonForUi() { return safeJson_(getObjectsBySheetName_(SH_SIMPANAN)); }

/** Aktivitas dashboard */
function getAktivitasKeuanganJsonForUi() {
  const ang = getObjectsBySheetName_(SH_ANGGOTA);
  const pin = getObjectsBySheetName_(SH_PINJAMAN);
  const ans = getObjectsBySheetName_(SH_ANGSURAN);
  const sim = getObjectsBySheetName_(SH_SIMPANAN);

  const mapNama = {};
  ang.forEach(a => {
    const id = String(a.ID || a['ID'] || '').trim();
    if (!id) return;
    mapNama[id] = { nama: (a.Nama || a['Nama'] || ''), hp: (a.HP || a['HP'] || '') };
  });

  const out = [];

  pin.forEach(p => {
    const t = p.Tanggal || p['Tanggal'];
    const idPin = p['ID Pinjaman'] || p.idPinjaman || '';
    const idAng = p['ID Anggota'] || p.idAnggota || '';
    const plafon = Number(p.Plafon || p.plafon || 0);
    const sisa = Number(p.SisaPokok || p.sisaPokok || 0);
    out.push({
      tanggal: t,
      tipe: 'PINJAMAN',
      idPinjaman: idPin,
      idAnggota: idAng,
      namaAnggota: (mapNama[idAng] && mapNama[idAng].nama) || '',
      nominal: plafon,
      sisaPokok: sisa,
      note: 'Pinjaman baru'
    });
  });

  ans.forEach(a => {
    const t = a.Tanggal || a['Tanggal'];
    const idPin = a['ID Pinjaman'] || a.idPinjaman || '';
    let idAng = '';
    const p = pin.find(x => String(x['ID Pinjaman'] || x.idPinjaman) === String(idPin));
    if (p) idAng = p['ID Anggota'] || p.idAnggota || '';

    out.push({
      tanggal: t,
      tipe: 'ANGSURAN',
      idPinjaman: idPin,
      idAnggota: idAng,
      namaAnggota: (mapNama[idAng] && mapNama[idAng].nama) || '',
      nominal: Number(a.Total || a.total || (Number(a.Pokok||0)+Number(a.Bunga||0)+Number(a.Denda||0))),
      sisaPokok: Number(a.SisaPokok || a.sisaPokok || 0),
      note: 'Pembayaran angsuran'
    });
  });

  sim.forEach(s => {
    const t = s.Tanggal || s['Tanggal'];
    const idAng = s['ID Anggota'] || s.idAnggota || s['ID Anggota '] || '';
    out.push({
      tanggal: t,
      tipe: 'SIMPANAN',
      idPinjaman: '',
      idAnggota: idAng,
      namaAnggota: (mapNama[idAng] && mapNama[idAng].nama) || '',
      nominal: Number(s.Total || s.total || 0),
      sisaPokok: 0,
      note: 'Simpanan masuk'
    });
  });

  out.sort((a,b) => {
    const ta = new Date(a.tanggal).getTime();
    const tb = new Date(b.tanggal).getTime();
    return (isNaN(tb) ? 0 : tb) - (isNaN(ta) ? 0 : ta);
  });

  return safeJson_(out.slice(0, 20));
}

// Alias utk frontend lama (kalau masih ada yang manggil)
function getAktivitasPinjamanJsonForUi() {
  return getAktivitasKeuanganJsonForUi();
}

/** Laporan ringkas */
function getLaporanRingkas() {
  const pin = getObjectsBySheetName_(SH_PINJAMAN);
  const ans = getObjectsBySheetName_(SH_ANGSURAN);
  const sim = getObjectsBySheetName_(SH_SIMPANAN);

  let totalPencairan = 0;
  let totalAngsuran = 0;
  let totalSimpanan = 0;
  let totalOutstanding = 0;

  pin.forEach(p => {
    totalPencairan += Number(p.Plafon || p.plafon || 0);
    totalOutstanding += Number(p.SisaPokok || p.sisaPokok || 0);
  });
  ans.forEach(a => totalAngsuran += Number(a.Total || a.total || 0));
  sim.forEach(s => totalSimpanan += Number(s.Total || s.total || 0));

  return { totalPencairan, totalAngsuran, totalSimpanan, totalOutstanding };
}

/** =========================
 * TUNGGAKAN MAP
 * ========================= */
function getTunggakanMapJsonForUi() {
  const ang = getObjectsBySheetName_(SH_ANGGOTA);
  const pin = getObjectsBySheetName_(SH_PINJAMAN);
  const ans = getObjectsBySheetName_(SH_ANGSURAN);

  const paidPokokByPin = {};
  ans.forEach(a => {
    const idPin = String(a['ID Pinjaman'] || a.idPinjaman || '').trim();
    if (!idPin) return;
    const pokok = Number(a.Pokok || a.pokok || 0) || 0;
    paidPokokByPin[idPin] = (paidPokokByPin[idPin] || 0) + pokok;
  });

  const today = new Date();
  const map = {};

  pin.forEach(p => {
    const idPin = String(p['ID Pinjaman'] || p.idPinjaman || '').trim();
    if (!idPin) return;

    const status = String(p.Status || p.status || '').trim().toUpperCase();
    const sisa   = Number(p.SisaPokok || p.sisaPokok || 0) || 0;

    if (status !== 'AKTIF' || sisa <= 0) {
      map[idPin] = { TunggakanHari: 0, NextDue: '', OverdueCount: 0 };
      return;
    }

    const tglMulai = p.Tanggal || p.tanggal;
    const plafon   = Number(p.Plafon || p.plafon || 0) || 0;
    const tenor    = Number(p.Tenor || p.tenor || 0) || 0;
    const rate     = Number(p.Bunga || p.bunga || 0) || 0;
    const metode   = String(p.MetodeBunga || p.metodeBunga || 'FLAT').toUpperCase();

    const schedule = buildJadwalAngsuranServer_({ tglMulai, plafon, tenor, rate, metode });
    const paidPokok = Number(paidPokokByPin[idPin] || 0) || 0;

    let paidCount = 0;
    let remainingPaidPokok = paidPokok;

    for (let i = 0; i < schedule.length; i++) {
      const needPokok = Number(schedule[i].pokok || 0) || 0;
      if (remainingPaidPokok + 0.000001 >= needPokok) {
        remainingPaidPokok -= needPokok;
        paidCount++;
      } else break;
    }

    const next = schedule[paidCount] || null;
    const nextDueDate = next ? next.tanggal : null;

    const dueByNow = schedule.filter(x =>
      x.tanggal && x.tanggal.getTime() <= endOfDay_(today).getTime()
    ).length;
    const overdueCount = Math.max(0, dueByNow - paidCount);

    let tunggakHari = 0;
    if (overdueCount > 0) {
      const earliestUnpaid = schedule[paidCount];
      if (earliestUnpaid && earliestUnpaid.tanggal) {
        tunggakHari = diffDays_(today, earliestUnpaid.tanggal);
        if (tunggakHari < 0) tunggakHari = 0;
      }
    }

    map[idPin] = {
      TunggakanHari: tunggakHari,
      NextDue: nextDueDate ? formatDateId_(nextDueDate) : '',
      OverdueCount: overdueCount
    };
  });

  return safeJson_(map);
}

/** ===== helper schedule server ===== */
function buildJadwalAngsuranServer_({ tglMulai, plafon, tenor, rate, metode }) {
  const start = (tglMulai instanceof Date) ? tglMulai : new Date(tglMulai);
  const P = Math.max(0, Number(plafon || 0));
  const n = Math.max(0, Number(tenor || 0));
  const r = Math.max(0, Number(rate || 0)) / 100; // per bulan

  const out = [];
  if (!P || !n || isNaN(start.getTime())) return out;

  let sisa = P;
  const pokokFlat = Math.ceil(P / n);

  let pmt = 0;
  if (metode === 'ANUITAS') {
    if (r > 0) pmt = (P * r) / (1 - Math.pow(1 + r, -n));
    else pmt = P / n;
    pmt = Math.round(pmt);
  }

  for (let i = 1; i <= n; i++) {
    const tgl = addMonths_(start, i);

    let pokok = Math.min(pokokFlat, sisa);
    let bunga = 0;

    if (metode === 'EFEKTIF') {
      bunga = Math.round(sisa * r);
    } else if (metode === 'ANUITAS') {
      bunga = Math.round(sisa * r);
      pokok = Math.max(0, Math.min(sisa, pmt - bunga));
    } else {
      bunga = Math.round(pokok * r); // FLAT
    }

    sisa = Math.max(0, sisa - pokok);

    out.push({ idx:i, tanggal:tgl, pokok, bunga, total:pokok+bunga, sisa });

    if (sisa <= 0) break;
  }

  return out;
}

function addMonths_(dt, m) {
  const d = new Date(dt);
  const day = d.getDate();
  d.setMonth(d.getMonth() + Number(m || 0));
  if (d.getDate() < day) d.setDate(0);
  return d;
}

function endOfDay_(dt) {
  const d = new Date(dt);
  d.setHours(23,59,59,999);
  return d;
}

function diffDays_(a, b) {
  const A = new Date(a); A.setHours(0,0,0,0);
  const B = new Date(b); B.setHours(0,0,0,0);
  return Math.floor((A.getTime() - B.getTime()) / 86400000);
}

function formatDateId_(d) {
  const dd = ('0' + d.getDate()).slice(-2);
  const mm = ('0' + (d.getMonth() + 1)).slice(-2);
  const yy = d.getFullYear();
  return dd + '/' + mm + '/' + yy;
}

/** =========================
 * TRIGGER + CACHE TUNGGAKAN
 * ========================= */
function setupDailyTunggakanTrigger() {
  _removeTriggerByHandler_(TRIGGER_FUNC_TUNGGAKAN);

  ScriptApp.newTrigger(TRIGGER_FUNC_TUNGGAKAN)
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .nearMinute(10)
    .create();

  return { success: true, message: '✅ Trigger harian tunggakan dibuat (tiap hari ~07:10 WIB).' };
}

function getDailyTunggakanTriggerStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const found = triggers.some(t => t.getHandlerFunction && t.getHandlerFunction() === TRIGGER_FUNC_TUNGGAKAN);
  return {
    success: true,
    message: found ? '✅ Trigger harian tunggakan: AKTIF.' : '⚠️ Trigger harian tunggakan: BELUM AKTIF.'
  };
}

function removeDailyTunggakanTrigger() {
  _removeTriggerByHandler_(TRIGGER_FUNC_TUNGGAKAN);
  return { success: true, message: '🧹 Trigger harian tunggakan dimatikan.' };
}

function _removeTriggerByHandler_(handlerName) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    try {
      if (t.getHandlerFunction && t.getHandlerFunction() === handlerName) {
        ScriptApp.deleteTrigger(t);
      }
    } catch (e) {}
  });
}

/** Job harian: hitung tunggakan dan simpan cache */
function runDailyTunggakanJob_() {
  try { setupKoperasi_(); } catch (e) {}

  const started = new Date();
  const json = getTunggakanMapJsonForUi();

  PropertiesService.getScriptProperties().setProperty(PROP_TUNGGAKAN_JSON, json || '{}');
  PropertiesService.getScriptProperties().setProperty(PROP_TUNGGAKAN_LAST, started.toISOString());

  try {
    const mapObj = JSON.parse(json || '{}');
    const totalPin = Object.keys(mapObj || {}).length;
    logAction_('TRIGGER', 'TUNGGAKAN_DAILY', 'cached=' + totalPin + ' pinjaman');
  } catch (e) {
    logAction_('TRIGGER', 'TUNGGAKAN_DAILY', 'cached (json parse failed)');
  }

  return { success: true, message: 'OK runDailyTunggakanJob_' };
}

function getTunggakanMapCachedJsonForUi() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PROP_TUNGGAKAN_JSON) || '{}';
}

function getTunggakanCacheInfo() {
  const props = PropertiesService.getScriptProperties();
  const last = props.getProperty(PROP_TUNGGAKAN_LAST) || '';
  return {
    success: true,
    lastRunIso: last,
    lastRunText: last ? Utilities.formatDate(new Date(last), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss') : '-'
  };
}

function runTunggakanNow() {
  runDailyTunggakanJob_();
  return getTunggakanCacheInfo();
}

/** =========================================
 * EMBEDDED FRONTEND HTML (dari index.rtf)
 * ========================================= */
const INDEX_HTML = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>KSL – Simpan Pinjam</title>

  <style>
    :root {
      --bg: #020617;
      --bg-soft: #020817;
      --card: #0b1120;
      --card-soft: #02091d;
      --border: #1f2937;
      --accent: #38bdf8;
      --accent-soft: rgba(56, 189, 248, 0.1);
      --accent-strong: #0ea5e9;
      --text: #e5e7eb;
      --muted: #9ca3af;
      --danger: #f97373;
      --danger-soft: rgba(248, 113, 113, 0.1);
      --radius-lg: 18px;
      --radius-md: 12px;
      --radius-pill: 999px;
      --shadow-soft: 0 18px 40px rgba(15, 23, 42, 0.7);
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      font-family: system-ui, -apple-system, BlinkMacSystemFont, "SF Pro Text",
        "Segoe UI", sans-serif;
    }

    body {
      background: radial-gradient(circle at top, #0b1120 0, #020617 38%, #000 100%);
      color: var(--text);
      min-height: 100vh;
    }

    .app {
      max-width: 1200px;
      margin: 0 auto;
      padding: 18px 12px 40px;
    }

    .main {
      background: linear-gradient(145deg, rgba(15, 23, 42, 0.98), rgba(15, 23, 42, 0.92));
      border-radius: 24px;
      border: 1px solid rgba(148, 163, 184, 0.15);
      box-shadow: var(--shadow-soft);
      padding: 18px 18px 22px;
    }

    .main-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      margin-bottom: 16px;
    }

    .main-title {
      font-size: 22px;
      font-weight: 600;
      letter-spacing: 0.02em;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .main-sub {
      font-size: 13px;
      color: var(--muted);
      margin-top: 4px;
    }

    .ksl-badge {
      font-size: 11px;
      padding: 3px 9px;
      border-radius: 999px;
      background: rgba(56, 189, 248, 0.09);
      border: 1px solid rgba(56, 189, 248, 0.4);
      color: var(--accent-strong);
      text-transform: uppercase;
      letter-spacing: 0.06em;
    }

    .mode-pill {
      font-size: 12px;
      padding: 5px 10px;
      border-radius: var(--radius-pill);
      background: rgba(15, 23, 42, 0.9);
      border: 1px solid rgba(55, 65, 81, 0.9);
      color: var(--muted);
      display: flex;
      align-items: center;
      gap: 6px;
      white-space: nowrap;
    }

    .mode-pill span {
      color: var(--accent);
      font-weight: 500;
    }

    .tab-row {
      display: flex;
      gap: 6px;
      padding: 4px;
      border-radius: var(--radius-pill);
      background: radial-gradient(circle at top left, rgba(15, 23, 42, 0.9), rgba(15, 23, 42, 0.96));
      border: 1px solid rgba(31, 41, 55, 0.9);
      margin-bottom: 14px;
      overflow-x: auto;
    }

    .tab-btn {
      border: none;
      background: transparent;
      padding: 6px 12px;
      border-radius: 999px;
      font-size: 12px;
      color: var(--muted);
      display: inline-flex;
      align-items: center;
      gap: 6px;
      cursor: pointer;
      white-space: nowrap;
      transition: all 0.18s ease;
    }

    .tab-btn span.dot {
      width: 6px;
      height: 6px;
      border-radius: 999px;
      background: rgba(148, 163, 184, 0.6);
    }

    .tab-btn.active {
      background: radial-gradient(circle at top, rgba(56, 189, 248, 0.1), rgba(8, 47, 73, 0.95));
      color: #e0f2fe;
      box-shadow: 0 0 0 1px rgba(56, 189, 248, 0.45);
    }

    .tab-btn.active span.dot {
      background: var(--accent);
    }

    .tab-btn:hover:not(.active) {
      background: rgba(15, 23, 42, 0.9);
      color: #e5e7eb;
    }

    .tab-content {
      display: none;
      animation: fadeIn 0.16s ease-out;
    }

    .tab-content.active {
      display: block;
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: translateY(4px); }
      to { opacity: 1; transform: translateY(0); }
    }

    .stat-grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }

    .stat-card {
      background: radial-gradient(circle at top, rgba(15, 23, 42, 0.96), rgba(15, 23, 42, 0.98));
      border-radius: var(--radius-lg);
      padding: 10px 11px;
      border: 1px solid rgba(31, 41, 55, 0.95);
      box-shadow: 0 14px 30px rgba(15, 23, 42, 0.8);
    }

    .stat-label {
      font-size: 11px;
      color: var(--muted);
      margin-bottom: 4px;
    }

    .stat-value {
      font-size: 18px;
      font-weight: 600;
      margin-bottom: 2px;
    }

    .stat-sub {
      font-size: 11px;
      color: rgba(148, 163, 184, 0.8);
    }

    .section-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 10px;
      margin-top: 4px;
    }

    .section-title {
      font-size: 14px;
      font-weight: 500;
    }

    .section-sub {
      font-size: 11px;
      color: var(--muted);
      margin-top: 2px;
    }

    .btn {
      border-radius: var(--radius-pill);
      border: 1px solid rgba(51, 65, 85, 0.9);
      background: rgba(15, 23, 42, 0.95);
      color: var(--text);
      font-size: 12px;
      padding: 6px 12px;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      cursor: pointer;
      transition: all 0.18s ease;
      white-space: nowrap;
    }

    .btn-primary {
      background: linear-gradient(135deg, #0ea5e9, #22d3ee);
      color: #0b1120;
      border-color: #38bdf8;
      box-shadow: 0 18px 30px rgba(56, 189, 248, 0.35);
    }

    .btn-primary:hover {
      filter: brightness(1.05);
      transform: translateY(-0.5px);
    }

    .btn-outline {
      background: transparent;
    }

    .btn-outline:hover {
      background: rgba(15, 23, 42, 0.9);
    }

    .btn-sm {
      padding: 4px 9px;
      font-size: 11px;
    }

    .btn-danger {
      border-color: rgba(248, 113, 113, 0.7);
      color: #fecaca;
      background: rgba(127, 29, 29, 0.3);
    }

    .btn-danger:hover {
      background: rgba(127, 29, 29, 0.5);
    }

    .table-wrap{
      background: radial-gradient(circle at top, rgba(15, 23, 42, 0.96), rgba(15, 23, 42, 0.99));
      border-radius: var(--radius-lg);
      border: 1px solid rgba(31, 41, 55, 0.95);
      box-shadow: 0 14px 30px rgba(15, 23, 42, 0.85);
      overflow-x: auto;     /* ✅ */
      overflow-y: hidden;   /* ✅ */
    }


    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      min-width: 650px;
    }

    thead {
      background: radial-gradient(circle at top, #020617, #020617);
    }

    th, td {
      padding: 7px 9px;
      border-bottom: 1px solid rgba(30, 41, 59, 1);
      text-align: left;
    }

    th {
      font-size: 11px;
      font-weight: 500;
      color: rgba(148, 163, 184, 0.9);
      text-transform: uppercase;
      letter-spacing: 0.04em;
    }

    tbody tr:hover {
      background: rgba(15, 23, 42, 0.95);
    }

    .pill-status {
      font-size: 11px;
      border-radius: 999px;
      padding: 2px 8px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border: 1px solid rgba(55, 65, 81, 0.9);
      background: rgba(15, 23, 42, 0.95);
    }

    .pill-status.aktif {
      border-color: rgba(56, 189, 248, 0.6);
      color: #bae6fd;
      background: rgba(8, 47, 73, 0.9);
    }

    .pill-status.nonaktif {
      border-color: rgba(148, 163, 184, 0.7);
      color: #e5e7eb;
      background: rgba(31, 41, 55, 0.9);
    }

    .flex {
      display: flex;
      align-items: center;
      gap: 6px;
    }

    .flex-right {
      margin-left: auto;
    }

    .input {
      background: rgba(15, 23, 42, 0.98);
      border-radius: var(--radius-md);
      border: 1px solid rgba(51, 65, 85, 0.9);
      padding: 6px 8px;
      color: var(--text);
      font-size: 12px;
      outline: none;
      min-width: 0;
    }

    .input::placeholder {
      color: rgba(148, 163, 184, 0.7);
    }

    .input:focus {
      border-color: var(--accent);
      box-shadow: 0 0 0 1px rgba(56, 189, 248, 0.5);
    }

    .input-sm {
      padding: 4px 7px;
      font-size: 11px;
    }

    .field-row {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
      margin-bottom: 8px;
    }

    .field {
      display: flex;
      flex-direction: column;
      gap: 3px;
    }

    .field label {
      font-size: 11px;
      color: var(--muted);
    }

    .field span.helper {
      font-size: 10px;
      color: rgba(148, 163, 184, 0.7);
    }

    /* Modal */
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.85);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 40;
      backdrop-filter: blur(8px);
    }

    .modal-backdrop.open {
      display: flex;
    }

    .modal {
      background: radial-gradient(circle at top, #020617, #020617);
      border-radius: 20px;
      border: 1px solid rgba(55, 65, 81, 0.95);
      box-shadow: 0 24px 60px rgba(15, 23, 42, 0.95);
      padding: 14px 14px 12px;
      width: 360px;
      max-width: 92vw;
    }

    .modal-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 8px;
    }

    .modal-title {
      font-size: 14px;
      font-weight: 500;
    }

    .modal-sub {
      font-size: 11px;
      color: var(--muted);
      margin-bottom: 8px;
    }

    .modal-footer {
      display: flex;
      justify-content: flex-end;
      gap: 6px;
      margin-top: 10px;
    }

    /* Toast */
    .toast-container {
      position: fixed;
      top: 12px;
      right: 12px;
      display: flex;
      flex-direction: column;
      gap: 8px;
      z-index: 50;
    }

    .toast {
      min-width: 220px;
      max-width: 280px;
      padding: 9px 11px;
      border-radius: 14px;
      background: radial-gradient(circle at top left, rgba(15, 23, 42, 0.98), rgba(15, 23, 42, 0.98));
      border: 1px solid rgba(51, 65, 85, 0.98);
      font-size: 11px;
      color: var(--text);
      display: flex;
      align-items: flex-start;
      gap: 8px;
      box-shadow: 0 14px 40px rgba(15, 23, 42, 0.95);
      animation: slideIn 0.18s ease-out;
    }

    .toast-success {
      border-color: rgba(56, 189, 248, 0.7);
    }

    .toast-error {
      border-color: rgba(248, 113, 113, 0.9);
    }

    .toast-icon {
      font-size: 13px;
      line-height: 1;
    }

    .toast-title {
      font-weight: 500;
      margin-bottom: 2px;
    }

    .toast-close {
      border: none;
      background: transparent;
      color: rgba(148, 163, 184, 0.9);
      font-size: 12px;
      cursor: pointer;
      margin-left: auto;
    }

    @keyframes slideIn {
      from {
        opacity: 0;
        transform: translateX(10px) translateY(-10px);
      }
      to {
        opacity: 1;
        transform: translateX(0) translateY(0);
      }
    }

    /* Responsive */
    @media (max-width: 800px) {
      .main-header {
        flex-direction: column;
        align-items: flex-start;
      }

      .stat-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }
    }

    @media (max-width: 600px) {
      .stat-grid {
        grid-template-columns: repeat(1, minmax(0, 1fr));
      }

      .main {
        padding: 14px;
      }

      .section-head {
        flex-direction: column;
        align-items: flex-start;
      }
    }
    /* ================================
    KSL / FINFLOW DATE INPUT PATCH
    ================================ */

      /* Bungkus date input */
      .date-wrap {
        position: relative;
        width: 100%;
      }

      /* Input date */
      .date-wrap input[type="date"] {
        width: 100%;
        padding-right: 36px; /* ruang icon */
      }

      /* SEMBUNYIKAN ICON NATIVE */
      .date-wrap input[type="date"]::-webkit-calendar-picker-indicator {
        opacity: 0;
        position: absolute;
        right: 0;
        width: 36px;
        height: 100%;
        cursor: pointer;
      }

      /* Icon kalender custom (PUTIH) */
      .date-wrap::after {
        content: "📅";
        position: absolute;
        right: 10px;
        top: 50%;
        transform: translateY(-50%);
        pointer-events: none;
        font-size: 14px;
        opacity: 0.9;
        filter: drop-shadow(0 0 6px rgba(56,189,248,0.5));
      }

      /* Fokus */
      .date-wrap input[type="date"]:focus + * {
        opacity: 1;
      }

      
    .link-btn {
      border: none;
      background: transparent;
      color: var(--accent);
      cursor: pointer;
      padding: 0;
      font: inherit;
      text-align: left;
    }
    .link-btn:hover {
      text-decoration: underline;
      filter: brightness(1.1);
    }
    .modal-wide {
      width: 920px;
      max-width: 96vw;
    }
    .mini-tabs {
      display: flex;
      gap: 6px;
      padding: 4px;
      border-radius: 999px;
      background: rgba(15, 23, 42, 0.75);
      border: 1px solid rgba(31, 41, 55, 0.9);
      margin: 10px 0 10px;
      overflow-x: auto;
    }
    .mini-tab {
      border: none;
      background: transparent;
      padding: 6px 10px;
      border-radius: 999px;
      font-size: 12px;
      color: var(--muted);
      cursor: pointer;
      white-space: nowrap;
    }
    .mini-tab.active {
      background: rgba(56, 189, 248, 0.12);
      color: #e0f2fe;
      box-shadow: 0 0 0 1px rgba(56, 189, 248, 0.35);
    }
    .detail-section { display:none; }
    .detail-section.active { display:block; }


    .pill-status.tunggak {
      border-color: rgba(248, 113, 113, 0.9);
      color: #fecaca;
      background: rgba(127, 29, 29, 0.35);
    }
    .pill-status.warn {
      border-color: rgba(251, 191, 36, 0.85);
      color: #fde68a;
      background: rgba(120, 53, 15, 0.25);
    }

    #jadwalPreviewWrap{
      max-height: 260px;
      overflow: auto;          /* ✅ vertical + horizontal */
      border-radius: 12px;
    }

    #jadwalPreviewWrap table{
      width: max-content;
      min-width: 720px;
    }

    #jadwalPreviewWrap thead th{
      position: sticky;
      top: 0;
      z-index: 2;
      background: #020617;
    }

    /* Scrollbar lebih rapi */
    #jadwalPreviewWrap::-webkit-scrollbar {
      height: 8px;
      width: 8px;
    }
    #jadwalPreviewWrap::-webkit-scrollbar-thumb {
      background: rgba(148,163,184,.35);
      border-radius: 999px;
    }

    /* Modal jadi kolom */
    .modal{
      display: flex;
      flex-direction: column;
    }

    /* Biar isi form fleksibel dan footer tetap di dalam */
    .modal form{
      display: flex;
      flex-direction: column;
      gap: 10px;
      flex: 1;
    }

    /* Footer: selalu di dalam card + rapi */
    .modal-footer{
      display: flex;
      justify-content: flex-end;
      align-items: center;
      gap: 10px;
      margin-top: 14px;
      width: 100%;
      flex-wrap: nowrap; /* penting: jangan sampai turun baris */
    }


    /* Kalau mau tombol rata kanan selalu */
    .modal-footer .btn{
      white-space: nowrap;
    }

    #jadwalPreviewWrap.table-wrap{
      width: 100%;
      overflow: auto;
    }

    /* ✅ PATCH FINAL: preview jadwal full (override yang lama) */
    #jadwalPreviewWrap table{
      width: 100% !important;
      min-width: 0 !important;
    }

    #jadwalPreviewWrap{
      overflow-x: hidden;  /* biar nggak geser kiri-kanan */
      overflow-y: auto;    /* scroll ke bawah aja */
    }

  </style>
</head>
<body>
  <div class="toast-container" id="toastContainer"></div>
  <datalist id="dlAnggota"></datalist>
  <datalist id="dlPinjaman"></datalist>


  <div class="app">
    <main class="main">
      <header class="main-header">
        <div>
          <div class="main-title">
            KSL – Simpan Pinjam
            <span class="ksl-badge">Kucing Storia Labs</span>
          </div>
          <div class="main-sub">
            Aplikasi koperasi simpan pinjam ringan berbasis Google Sheet & Apps Script.
          </div>
        </div>
        <div class="mode-pill">
          Mode: <span>Web App & Sheet</span>
        </div>
      </header>

      <!-- TOP TABS -->
      <div class="tab-row">
        <button class="tab-btn active" data-tab="dashboard" onclick="setTab('dashboard')">
          <span class="dot"></span> Dashboard
        </button>
        <button class="tab-btn" data-tab="anggota" onclick="setTab('anggota')">
          <span class="dot"></span> Anggota
        </button>
        <button class="tab-btn" data-tab="pinjaman" onclick="setTab('pinjaman')">
          <span class="dot"></span> Pinjaman
        </button>
        <button class="tab-btn" data-tab="angsuran" onclick="setTab('angsuran')">
          <span class="dot"></span> Angsuran
        </button>
        <button class="tab-btn" data-tab="simpanan" onclick="setTab('simpanan')">
          <span class="dot"></span> Simpanan
        </button>
        <button class="tab-btn" data-tab="laporan" onclick="setTab('laporan')">
          <span class="dot"></span> Laporan
        </button>
        <button class="tab-btn" data-tab="pengaturan" onclick="setTab('pengaturan')">
          <span class="dot"></span> Pengaturan
        </button>
      </div>

      <!-- DASHBOARD -->
      <section class="tab-content active" data-tab-content="dashboard">
        <div class="stat-grid">
          <div class="stat-card">
            <div class="stat-label">Total Anggota</div>
            <div class="stat-value" id="statAnggota">–</div>
            <div class="stat-sub">Anggota terdaftar</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Pinjaman Aktif</div>
            <div class="stat-value" id="statPinjamanAktif">–</div>
            <div class="stat-sub">Kontrak berjalan</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Outstanding</div>
            <div class="stat-value" id="statOutstanding">–</div>
            <div class="stat-sub">Sisa pokok pinjaman</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Total Simpanan</div>
            <div class="stat-value" id="statSimpanan">–</div>
            <div class="stat-sub">Wajib + sukarela</div>
          </div>
        </div>

        <div class="section-head">
          <div>
            <div class="section-title">Aktivitas Pinjaman</div>
            <div class="section-sub">Ringkasan daftar pinjaman (sample view)</div>
          </div>
          <button class="btn btn-outline btn-sm" onclick="setTab('pinjaman')">
            Lihat semua pinjaman
          </button>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Tanggal</th>
                <th>Aktivitas</th>
                <th>ID Pinjaman</th>
                <th>Anggota</th>
                <th>Nominal</th>
                <th>Sisa Pokok</th>
              </tr>
            </thead>
            <tbody id="tblDashboardPinjaman">
              <tr>
                <td colspan="6">Memuat data pinjaman...</td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>

      <!-- ANGGOTA -->
      <section class="tab-content" data-tab-content="anggota">
        <div class="section-head">
          <div>
            <div class="section-title">Data Anggota</div>
            <div class="section-sub">Kelola anggota koperasi simpan pinjam.</div>
          </div>
          <div class="flex flex-right">
            <input
              type="text"
              id="searchAnggota"
              class="input input-sm"
              placeholder="Cari nama / HP..."
              oninput="filterAnggota()"
            />
            <button class="btn btn-primary btn-sm" onclick="openAnggotaModal()">
              + Tambah Anggota
            </button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID</th>
                <th>Nama</th>
                <th>HP</th>
                <th>Alamat</th>
                <th>Tgl Daftar</th>
                <th>Status</th>
                <th>Total Pinjaman</th>
                <th>Total Simpanan</th>
                <th>Aksi</th>
              </tr>
            </thead>
            <tbody id="tblAnggota">
              <tr><td colspan="9">Memuat data anggota...</td></tr>
            </tbody>
          </table>
        </div>
      </section>

      <!-- PINJAMAN -->
      <section class="tab-content" data-tab-content="pinjaman">
        <div class="section-head">
          <div>
            <div class="section-title">Data Pinjaman</div>
            <div class="section-sub">Kelola pengajuan dan kontrak pinjaman.</div>
          </div>
          <div class="flex flex-right">
            <button class="btn btn-primary btn-sm" onclick="openPinjamanModal()">
              + Tambah Pinjaman
            </button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID Pinjaman</th>
                <th>Anggota</th>
                <th>Tanggal</th>
                <th>Plafon</th>
                <th>Tenor</th>
                <th>Bunga</th>
                <th>Jenis</th>
                <th>Status</th>
                <th>Sisa Pokok</th>
                <th>Aksi</th>
              </tr>
            </thead>
            <tbody id="tblPinjaman">
              <tr><td colspan="10">Memuat data pinjaman...</td></tr>
            </tbody>
          </table>
        </div>
      </section>

      <!-- ANGSURAN -->
      <section class="tab-content" data-tab-content="angsuran">
        <div class="section-head">
          <div>
            <div class="section-title">Angsuran</div>
            <div class="section-sub">Input pembayaran pokok/bunga/denda. Sisa pokok otomatis berkurang.</div>
          </div>
          <div class="flex flex-right">
            <button class="btn btn-primary btn-sm" onclick="openAngsuranModal()">+ Tambah Angsuran</button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID Pinjaman</th>
                <th>Tanggal</th>
                <th>Pokok</th>
                <th>Bunga</th>
                <th>Denda</th>
                <th>Total</th>
                <th>Sisa Pokok</th>
              </tr>
            </thead>
            <tbody id="tblAngsuran">
              <tr><td colspan="7">Memuat data angsuran...</td></tr>
            </tbody>
          </table>
        </div>
      </section>


      <!-- SIMPANAN -->
      <section class="tab-content" data-tab-content="simpanan">
        <div class="section-head">
          <div>
            <div class="section-title">Simpanan</div>
            <div class="section-sub">Input simpanan wajib & sukarela.</div>
          </div>
          <div class="flex flex-right">
            <button class="btn btn-primary btn-sm" onclick="openSimpananModal()">+ Tambah Simpanan</button>
          </div>
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID Anggota</th>
                <th>Tanggal</th>
                <th>Wajib</th>
                <th>Sukarela</th>
                <th>Total</th>
              </tr>
            </thead>
            <tbody id="tblSimpanan">
              <tr><td colspan="5">Memuat data simpanan...</td></tr>
            </tbody>
          </table>
        </div>
      </section>


      <!-- LAPORAN -->
      <section class="tab-content" data-tab-content="laporan">
        <div class="section-head">
          <div>
            <div class="section-title">Laporan Ringkas</div>
            <div class="section-sub">Rekap cepat pencairan, angsuran, simpanan, outstanding.</div>
          </div>
          <div class="flex flex-right">
            <button class="btn btn-outline btn-sm" onclick="loadLaporan()">Refresh</button>
          </div>
        </div>

        <div class="stat-grid">
          <div class="stat-card">
            <div class="stat-label">Total Pencairan</div>
            <div class="stat-value" id="lapPencairan">–</div>
            <div class="stat-sub">Akumulasi plafon</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Total Angsuran Masuk</div>
            <div class="stat-value" id="lapAngsuran">–</div>
            <div class="stat-sub">Akumulasi total bayar</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Total Simpanan Masuk</div>
            <div class="stat-value" id="lapSimpanan">–</div>
            <div class="stat-sub">Wajib + sukarela</div>
          </div>
          <div class="stat-card">
            <div class="stat-label">Outstanding</div>
            <div class="stat-value" id="lapOutstanding">–</div>
            <div class="stat-sub">Sisa pokok seluruh pinjaman</div>
          </div>
        </div>
      </section>

      <!-- PENGATURAN -->
      <section class="tab-content" data-tab-content="pengaturan">
        <div class="section-head">
          <div>
            <div class="section-title">Pengaturan</div>
            <div class="section-sub">
              Trigger & utilitas sistem.
            </div>
          </div>
        </div>

        <div class="table-wrap" style="padding:12px;">
          <div class="section-title" style="margin-bottom:6px;">Reminder / Flag Tunggakan</div>
          <div class="section-sub" style="margin-bottom:10px;">
            Klik tombol untuk membuat / memperbarui trigger harian (otomatis jalan tiap hari).
          </div>

          <div class="flex" style="gap:10px; flex-wrap:wrap;">
            <button class="btn btn-primary btn-sm" onclick="setupTriggerTunggakanUi()">
              ⏰ Aktifkan Trigger Harian
            </button>

            <button class="btn btn-outline btn-sm" onclick="checkTriggerTunggakanUi()">
              🔎 Cek Status Trigger
            </button>

            <button class="btn btn-danger btn-sm" onclick="removeTriggerTunggakanUi()">
              🧹 Matikan Trigger
            </button>
          </div>

          <div class="section-sub" style="margin-top:10px;">
            Catatan: klik pertama kali akan minta izin Google (normal).
          </div>
        </div>
      </section>

    </main>
  </div>
      <!-- MODAL ANGSURAN -->
      <div class="modal-backdrop" id="modalAngsuran">
      <div class="modal">
        <div class="modal-head">
          <div><div class="modal-title">Tambah Angsuran</div></div>
          <button class="toast-close" onclick="closeAngsuranModal()">✕</button>
        </div>
        <div class="modal-sub">Sisa pokok otomatis berkurang berdasarkan nilai Pokok.</div>

        <form onsubmit="submitAngsuran(event)">
          <div class="field-row">
            <div class="field">
              <label>ID Pinjaman</label>
              <input
                type="text"
                id="angsuranIdPinjaman"
                class="input input-sm"
                list="dlPinjaman"
                placeholder="Ketik ID Pinjaman… (contoh: PIN-0001)"
                required
              />
              <span class="helper">Ketik ID pinjaman lalu pilih dari daftar.</span>
            </div>
            <div class="field">
              <label>Tanggal</label>
              <div class="date-wrap"><input type="date" id="angsuranTanggal" class="input input-sm"/></div>
            </div>
          </div>

          <div class="field-row">
            <div class="field">
              <label>Pokok</label>
              <input id="angsuranPokok" class="input input-sm money" placeholder="0" />
            </div>
            <div class="field">
              <label>Bunga</label>
              <input id="angsuranBunga" class="input input-sm money" placeholder="0" />
            </div>
          </div>

          <div class="field-row">
            <div class="field">
              <label>Denda</label>
              <input id="angsuranDenda" class="input input-sm money" placeholder="0" />
            </div>
            <div class="field">
              <label>Total</label>
              <input id="angsuranTotal" class="input input-sm money" placeholder="(auto)" />
              <span class="helper">Boleh dikosongkan, akan dihitung dari pokok+bunga+denda.</span>
            </div>
          </div>

          <div class="modal-footer">
            <button type="button" class="btn btn-outline btn-sm" onclick="closeAngsuranModal()">Batal</button>
            <button type="submit" class="btn btn-primary btn-sm">Simpan</button>
          </div>
        </form>
      </div>
    </div>

     <!-- MODAL SIMPANAN -->
    <div class="modal-backdrop" id="modalSimpanan">
      <div class="modal">
        <div class="modal-head">
          <div><div class="modal-title">Tambah Simpanan</div></div>
          <button class="toast-close" onclick="closeSimpananModal()">✕</button>
        </div>
        <div class="modal-sub">Input simpanan wajib & sukarela untuk anggota.</div>

        <form onsubmit="submitSimpanan(event)">
          <div class="field-row">
            <div class="field">
              <label>ID Anggota</label>
              <input
                type="text"
                id="simpananIdAnggota"
                class="input input-sm"
                list="dlAnggota"
                placeholder="Ketik ID / nama / hp… (contoh: AG-0001)"
                required
              />
              <span class="helper">Ketik ID, nama, atau HP lalu pilih dari saran.</span>
            </div>

            <div class="field">
              <label>Tanggal</label>
              <div class="date-wrap">
                <input type="date" id="simpananTanggal" class="input input-sm" />
              </div>
            </div>
          </div>

          <div class="field-row">
            <div class="field">
              <label>Wajib</label>
              <input id="simpananWajib" class="input input-sm money" placeholder="0" />
            </div>
            <div class="field">
              <label>Sukarela</label>
              <input id="simpananSukarela" class="input input-sm money" placeholder="0" />
            </div>
          </div>

          <div class="modal-footer">
            <button type="button" class="btn btn-outline btn-sm" onclick="closeSimpananModal()">Batal</button>
            <button type="submit" class="btn btn-primary btn-sm">Simpan</button>
          </div>
        </form>
      </div>
    </div>



  <!-- MODAL ANGGOTA -->
  <div class="modal-backdrop" id="modalAnggota">
    <div class="modal">
      <div class="modal-head">
        <div>
          <div class="modal-title" id="modalAnggotaTitle">Tambah Anggota</div>
        </div>
        <button class="toast-close" onclick="closeAnggotaModal()">✕</button>
      </div>
      <div class="modal-sub">
        Lengkapi data dasar anggota. Tanggal daftar akan otomatis hari ini jika dikosongkan.
      </div>

      <form id="formAnggota" onsubmit="submitAnggota(event)">
        <input type="hidden" id="anggotaId" />

        <div class="field-row">
          <div class="field">
            <label>Nama</label>
            <input type="text" id="anggotaNama" class="input input-sm" required />
          </div>
          <div class="field">
            <label>No. HP</label>
            <input type="text" id="anggotaHp" class="input input-sm" />
          </div>
        </div>

        <div class="field">
          <label>Alamat</label>
          <input type="text" id="anggotaAlamat" class="input input-sm" />
        </div>

        <div class="field-row">
          <div class="field">
            <label>Tanggal Daftar</label>
            <div class="date-wrap">
              <input type="date" id="anggotaTglDaftar" class="input input-sm" />
            </div>

          </div>
          <div class="field">
            <label>Status</label>
            <select id="anggotaStatus" class="input input-sm">
              <option value="AKTIF">AKTIF</option>
              <option value="NONAKTIF">NONAKTIF</option>
            </select>
          </div>
        </div>

        <div class="field">
          <label>Catatan</label>
          <input type="text" id="anggotaCatatan" class="input input-sm" />
        </div>

        <div class="modal-footer">
          <button type="button" class="btn btn-outline btn-sm" onclick="closeAnggotaModal()">Batal</button>
          <button type="submit" class="btn btn-primary btn-sm">Simpan</button>
        </div>
      </form>
    </div>
  </div>


      <!-- MODAL DETAIL ANGGOTA -->
          <div class="modal-backdrop" id="modalDetailAnggota">
            <div class="modal modal-wide">
              <div class="modal-head">
                <div>
                  <div class="modal-title" id="detailAnggotaTitle">Detail Anggota</div>
                  <div class="modal-sub" id="detailAnggotaSub">–</div>
                </div>
                <button class="toast-close" onclick="closeDetailAnggotaModal()">✕</button>
              </div>

              <!-- mini tabs -->
              <div class="mini-tabs">
                <button class="mini-tab active" data-dtab="ringkas" onclick="setDetailTab('ringkas')">Ringkas</button>
                <button class="mini-tab" data-dtab="pinjaman" onclick="setDetailTab('pinjaman')">Pinjaman</button>
                <button class="mini-tab" data-dtab="angsuran" onclick="setDetailTab('angsuran')">Angsuran</button>
                <button class="mini-tab" data-dtab="simpanan" onclick="setDetailTab('simpanan')">Simpanan</button>
              </div>

              <!-- RINGKAS -->
              <div class="detail-section active" data-dcontent="ringkas">
                <div class="stat-grid" style="margin-top:6px;">
                  <div class="stat-card">
                    <div class="stat-label">Total Pinjaman</div>
                    <div class="stat-value" id="dTotalPinjaman">–</div>
                    <div class="stat-sub">Akumulasi plafon</div>
                  </div>
                  <div class="stat-card">
                    <div class="stat-label">Outstanding</div>
                    <div class="stat-value" id="dOutstanding">–</div>
                    <div class="stat-sub">Sisa pokok berjalan</div>
                  </div>
                  <div class="stat-card">
                    <div class="stat-label">Total Angsuran Masuk</div>
                    <div class="stat-value" id="dTotalAngsuran">–</div>
                    <div class="stat-sub">Akumulasi total bayar</div>
                  </div>
                  <div class="stat-card">
                    <div class="stat-label">Total Simpanan</div>
                    <div class="stat-value" id="dTotalSimpanan">–</div>
                    <div class="stat-sub">Wajib + sukarela</div>
                  </div>
                </div>
              </div>

              <!-- PINJAMAN -->
              <div class="detail-section" data-dcontent="pinjaman">
                <div class="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>ID Pinjaman</th>
                        <th>Tanggal</th>
                        <th>Plafon</th>
                        <th>Status</th>
                        <th>Sisa Pokok</th>
                      </tr>
                    </thead>
                    <tbody id="dTblPinjaman">
                      <tr><td colspan="5">Memuat...</td></tr>
                    </tbody>
                  </table>
                </div>
              </div>

              <!-- ANGSURAN -->
              <div class="detail-section" data-dcontent="angsuran">
                <div class="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>ID Pinjaman</th>
                        <th>Tanggal</th>
                        <th>Pokok</th>
                        <th>Bunga</th>
                        <th>Denda</th>
                        <th>Total</th>
                      </tr>
                    </thead>
                    <tbody id="dTblAngsuran">
                      <tr><td colspan="6">Memuat...</td></tr>
                    </tbody>
                  </table>
                </div>
              </div>

              <!-- SIMPANAN -->
              <div class="detail-section" data-dcontent="simpanan">
                <div class="table-wrap">
                  <table>
                    <thead>
                      <tr>
                        <th>Tanggal</th>
                        <th>Wajib</th>
                        <th>Sukarela</th>
                        <th>Total</th>
                      </tr>
                    </thead>
                    <tbody id="dTblSimpanan">
                      <tr><td colspan="4">Memuat...</td></tr>
                    </tbody>
                  </table>
                </div>
              </div>

              <div class="modal-footer">
                <button type="button" class="btn btn-outline btn-sm" onclick="closeDetailAnggotaModal()">Tutup</button>
              </div>
            </div>
          </div>

  <!-- MODAL PINJAMAN -->
  <div class="modal-backdrop" id="modalPinjaman">
    <div class="modal">
      <div class="modal-head">
        <div>
          <div class="modal-title" id="modalPinjamanTitle">Tambah Pinjaman</div>
        </div>
        <button class="toast-close" onclick="closePinjamanModal()">✕</button>
      </div>
      <div class="modal-sub">
        Tentukan anggota, plafon, tenor, dan bunga pinjaman.
      </div>

      <form id="formPinjaman" onsubmit="submitPinjaman(event)">
        <input type="hidden" id="pinjamanId" />

        <div class="field-row">
          <div class="field">
            <label>ID Anggota</label>
            <input
              type="text"
              id="pinjamanIdAnggota"
              class="input input-sm"
              list="dlAnggota"
              placeholder="Ketik ID / nama / hp… (contoh: AG-0001)"
              required
            />
            <span class="helper">Cari anggota: ketik ID, nama, atau HP lalu pilih saran.</span>
          </div>

          <div class="field">
            <label>Tanggal Pinjaman</label>
            <div class="date-wrap">
              <input type="date" id="pinjamanTanggal" class="input input-sm" />
            </div>
          </div>
        </div>

        <div class="field-row">
          <div class="field">
            <label>Plafon</label>
            <input
              type="text"
              id="pinjamanPlafon"
              class="input input-sm money"
              placeholder="0"
            />
          </div>

          <div class="field">
            <label>Tenor (bulan)</label>
            <input
              type="number"
              id="pinjamanTenor"
              class="input input-sm"
              min="1"
              step="1"
            />
          </div>
        </div>

        <div class="field-row">
          <div class="field">
            <label>Bunga (%)</label>
            <input
              type="number"
              id="pinjamanBunga"
              class="input input-sm"
              min="0"
              step="0.1"
            />
          </div>

          <div class="field">
            <label>Jenis</label>
            <select id="pinjamanJenis" class="input input-sm">
              <option value="REGULER">REGULER</option>
              <option value="KILAT">KILAT</option>
              <option value="USAHA">USAHA</option>
            </select>
          </div>
        </div>

        <div class="field-row">
          <div class="field">
            <label>Metode Bunga</label>
            <select id="pinjamanMetodeBunga" class="input input-sm">
              <option value="FLAT">FLAT (pokok tetap)</option>
              <option value="EFEKTIF">EFEKTIF (bunga dari sisa pokok)</option>
              <option value="ANUITAS">ANUITAS (cicilan total tetap)</option>
            </select>
            <span class="helper">Dipakai untuk perhitungan Bayar Cepat & jadwal angsuran.</span>
          </div>

          <div class="field">
            <label>Status</label>
            <select id="pinjamanStatus" class="input input-sm">
              <option value="AKTIF">AKTIF</option>
              <option value="LUNAS">LUNAS</option>
              <option value="TUNDA">TUNDA</option>
            </select>
          </div>
        </div>

        <!-- ✅ PREVIEW (full lebar) -->
        <div id="jadwalPreviewWrap" class="table-wrap" style="margin-top:10px; display:none;">
          <table id="tblJadwalPreview">
            <thead>
              <tr>
                <th>Bulan</th>
                <th>Pokok</th>
                <th>Bunga</th>
                <th>Total</th>
                <th>Sisa Pokok</th>
              </tr>
            </thead>
            <tbody id="tbodyJadwalPreview">
              <tr>
                <td colspan="5" style="text-align:center; opacity:.6;">
                  Klik "📆 Preview Jadwal" untuk melihat simulasi.
                </td>
              </tr>
            </tbody>
          </table>
        </div>
        <!-- /PREVIEW -->

        <div class="modal-footer">
          <button type="button" class="btn btn-outline btn-sm" onclick="closePinjamanModal()">Batal</button>
          <button type="button" class="btn btn-outline btn-sm" onclick="previewJadwalPinjaman()">📆 Preview Jadwal</button>
          <button type="submit" class="btn btn-primary btn-sm">Simpan</button>
        </div>
      </form>

    </div>
  </div>

      <script>
      console.log('KSL FRONTEND BUILD: 999');
      let anggotaData = [];
      let pinjamanData = [];
      let simpananData = [];
      let angsuranData = [];
      let detailAnggotaId = '';
      let tunggakanMap = {}; 


      document.addEventListener('DOMContentLoaded', function () {
        console.log('DOMContentLoaded fired');

        loadDashboard();
        loadAnggota();   // sekarang otomatis lewat pingVersion
        loadPinjaman();

        loadSimpananCache(() => {
          renderAnggota(); // refresh kalau anggota sudah keburu tampil
        });
        loadAngsuranCache(() => {});

        autoApplyFlagTunggakanOnce_();

      });

      function buildAnggotaDatalist() {
        const dl = document.getElementById('dlAnggota');
        if (!dl) return;

        dl.innerHTML = (anggotaData || []).map(a => {
          const id   = String(a.ID || a.id || '').trim();
          const nama = String(a.Nama || a.nama || '').trim();
          const hp   = String(a.HP || a.hp || '').trim();

          // user bisa ketik: ID / Nama / HP
          // value sengaja gabungan biar searchable
          const value = \`\${id} — \${nama}\${hp ? ' (' + hp + ')' : ''}\`;

          return \`<option value="\${value}"></option>\`;
        }).join('');
      }

      function buildPinjamanDatalist() {
        const dl = document.getElementById('dlPinjaman');
        if (!dl) return;

        dl.innerHTML = (pinjamanData || []).map(p => {
          const idPin = String(p['ID Pinjaman'] || p.idPinjaman || '').trim();
          const idAng = String(p['ID Anggota'] || p.idAnggota || '').trim();

          // ambil nama anggota (opsional, tapi UX bagus)
          const ang = (anggotaData || []).find(a =>
            String(a.ID || a.id) === idAng
          );
          const nama = ang ? (ang.Nama || ang.nama || '') : '';

          // label searchable
          const value = \`\${idPin}\${nama ? ' — ' + nama : ''}\`;

          return \`<option value="\${value}"></option>\`;
        }).join('');
      }


      function setTab(tab) {
        const target = String(tab || '').trim().toLowerCase();

        const btns = document.querySelectorAll('.tab-btn');
        const contents = document.querySelectorAll('.tab-content');

        btns.forEach((b) => {
          const t = String(b.dataset.tab || '').trim().toLowerCase();
          if (t === target) b.classList.add('active');
          else b.classList.remove('active');
        });

        contents.forEach((c) => {
          const t = String(c.dataset.tabContent || '').trim().toLowerCase();
          if (t === target) c.classList.add('active');
          else c.classList.remove('active');
        });

        if (target === 'dashboard') {
          loadDashboard();
        } else if (target === 'angsuran') {
          loadAngsuran();
        } else if (target === 'simpanan') {
          loadSimpanan();
        } else if (target === 'laporan') {
          loadLaporan();
        }
      }

      


      /* TOAST */
      function showToast(message, type) {
        const container = document.getElementById('toastContainer');
        const toast = document.createElement('div');
        toast.className = 'toast ' + (type === 'error' ? 'toast-error' : 'toast-success');

        const icon = document.createElement('div');
        icon.className = 'toast-icon';
        icon.textContent = type === 'error' ? '⚠️' : '✅';

        const body = document.createElement('div');
        const title = document.createElement('div');
        title.className = 'toast-title';
        title.textContent = type === 'error' ? 'Gagal' : 'Berhasil';

        const msg = document.createElement('div');
        msg.textContent = message;

        body.appendChild(title);
        body.appendChild(msg);

        const closeBtn = document.createElement('button');
        closeBtn.className = 'toast-close';
        closeBtn.textContent = '✕';
        closeBtn.onclick = () => container.removeChild(toast);

        toast.appendChild(icon);
        toast.appendChild(body);
        toast.appendChild(closeBtn);

        container.appendChild(toast);

        setTimeout(() => {
          if (container.contains(toast)) {
            container.removeChild(toast);
          }
        }, 3500);
      }

      /* DASHBOARD */
      function loadDashboard() {
        if (!google || !google.script) return;

        // kartu statistik (sudah ada)
        google.script.run
          .withSuccessHandler((res) => {
            if (!res) return;
            document.getElementById('statAnggota').textContent = res.totalAnggota ?? 0;
            document.getElementById('statPinjamanAktif').textContent = res.totalPinjamanAktif ?? 0;
            document.getElementById('statOutstanding').textContent = formatRupiah(res.totalOutstanding || 0);
            document.getElementById('statSimpanan').textContent = formatRupiah(res.totalSimpanan || 0);
          })
          .withFailureHandler((err) => showToast('Gagal memuat dashboard: ' + err.message, 'error'))
          .getDashboardData();

        // aktivitas terbaru (8 data)
        google.script.run
          .withSuccessHandler((json) => {
            let list = [];
            try { list = json ? JSON.parse(json) : []; } catch(e){ list = []; }
            renderDashboardAktivitas(list);
          })
          .withFailureHandler((err) => {
            const tbody = document.getElementById('tblDashboardPinjaman');
            if (tbody) tbody.innerHTML = \`<tr><td colspan="6">Gagal memuat aktivitas: \${err.message}</td></tr>\`;
          })
          .getAktivitasPinjamanJsonForUi();
      }


      
      function renderDashboardAktivitas(list) {
        const tbody = document.getElementById('tblDashboardPinjaman');
        if (!tbody) return;

        // ✅ FILTER: hanya PINJAMAN + ANGSURAN (SIMPANAN disembunyikan di section ini)
        // PATCH: dukung 'PINJAMAN_BARU' agar kompatibel dengan backend patch
        const filtered = (Array.isArray(list) ? list : []).filter(x =>
          x && (x.tipe === 'PINJAMAN' || x.tipe === 'PINJAMAN_BARU' || x.tipe === 'ANGSURAN')
        );

        if (!filtered.length) {
          tbody.innerHTML = '<tr><td colspan="6">Belum ada aktivitas pinjaman.</td></tr>';
          return;
        }

        const rows = filtered.slice(0, 8).map(x => {
          const tgl = formatDate(x.tanggal);

          // PATCH: label pinjaman baru untuk 2 tipe
          const tipe = (x.tipe === 'PINJAMAN' || x.tipe === 'PINJAMAN_BARU')
            ? 'Pinjaman Baru'
            : 'Angsuran';

          const anggota = (x.idAnggota || '-') + (x.namaAnggota ? (' — ' + x.namaAnggota) : '');
          const idPin = x.idPinjaman || '-';

          return \`
            <tr>
              <td>\${tgl}</td>
              <td>\${tipe}</td>
              <td>\${idPin}</td>
              <td>\${anggota}</td>
              <td>\${formatRupiah(x.nominal || 0)}</td>
              <td>\${formatRupiah(x.sisaPokok || 0)}</td>
            </tr>
          \`;
        }).join('');

        tbody.innerHTML = rows;
      }



      /* ANGGOTA */
      function loadAnggota() {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((json) => {
            console.log('ANGGOTA JSON dari server:', json);

            let list = [];
            try {
              list = json ? JSON.parse(json) : [];
            } catch (e) {
              console.error('Gagal parse JSON anggota:', e);
              list = [];
            }

            anggotaData = Array.isArray(list) ? list : [];
            buildAnggotaDatalist();
            renderAnggota();
          })
          .withFailureHandler((err) => {
            const tbody = document.getElementById('tblAnggota');
            tbody.innerHTML =
              '<tr><td colspan="7">Gagal memuat data anggota: ' + err.message + '</td></tr>';
            console.error('Gagal getAnggotaJsonForUi:', err);
          })
          .getAnggotaJsonForUi();
      }

      function buildTotalPinjamanByAnggota() {
        const map = {};
        (pinjamanData || []).forEach(p => {
          const idAng = String(p['ID Anggota'] || p.idAnggota || '').trim();
          if (!idAng) return;
          const plafon = Number(p.Plafon || p.plafon || 0) || 0;
          map[idAng] = (map[idAng] || 0) + plafon;
        });
        return map;
      }

      function buildTotalSimpananByAnggota() {
        const map = {};
        (simpananData || []).forEach(s => {
          const idAng = String(s['ID Anggota'] || s.idAnggota || '').trim();
          if (!idAng) return;

          // kalau server sudah punya Total pakai itu, kalau tidak: wajib+sukarela
          const total = (s.Total != null || s.total != null)
            ? (Number(s.Total || s.total || 0) || 0)
            : ((Number(s.Wajib || s.wajib || 0) || 0) + (Number(s.Sukarela || s.sukarela || 0) || 0));

          map[idAng] = (map[idAng] || 0) + total;
        });
        return map;
      }


      function renderAnggota() {
        const tbody = document.getElementById('tblAnggota');

        const totalPinjamanMap = buildTotalPinjamanByAnggota();
        const totalSimpananMap = buildTotalSimpananByAnggota();

        if (!anggotaData || !anggotaData.length) {
          tbody.innerHTML = '<tr><td colspan="9">Belum ada data anggota.</td></tr>';
          return;
        }

        const keyword = (document.getElementById('searchAnggota').value || '').toLowerCase();

        const rows = anggotaData
          .filter((a) => {
            if (!keyword) return true;
            const nama = String(a.Nama || a.nama || '').toLowerCase();
            const hp = String(a.HP || a.hp || '').toLowerCase();
            return nama.includes(keyword) || hp.includes(keyword);
          })
          .map((a) => {
            const id     = a.ID || a.id || '';
            const nama   = a.Nama || a.nama || '';
            const hp     = a.HP || a.hp || '';
            const alamat = a.Alamat || a.alamat || '';
            const tgl    = formatDate(a.TglDaftar || a.tglDaftar);
            const status = String(a.Status || a.status || '');
            const badgeClass =
              status === 'AKTIF' ? 'pill-status aktif' : 'pill-status nonaktif';

            // ✅ ambil total berdasarkan ID anggota
            const totalPinjaman = totalPinjamanMap[String(id).trim()] || 0;
            const totalSimpanan = totalSimpananMap[String(id).trim()] || 0;

            return \`
              <tr>
                <td>\${id}</td>
                <td>
                  <button class="link-btn" onclick="openDetailAnggota('\${id}')">\${nama}</button>
                </td>
                <td>\${hp}</td>
                <td>\${alamat}</td>
                <td>\${tgl}</td>
                <td><span class="\${badgeClass}">\${status || '-'}</span></td>

                <!-- ✅ TAMBAHAN -->
                <td>\${formatRupiah(totalPinjaman)}</td>
                <td>\${formatRupiah(totalSimpanan)}</td>

                <td>
                  <div class="flex">
                    <button class="btn btn-outline btn-sm" onclick="openAnggotaModal('\${id}')">Edit</button>
                    <button class="btn btn-danger btn-sm" onclick="confirmDeleteAnggota('\${id}')">Hapus</button>
                  </div>
                </td>
              </tr>\`;
          })
          .join('');

        tbody.innerHTML = rows;
      }

      function setDetailTab(tab) {
        const target = String(tab || '').trim().toLowerCase();
        document.querySelectorAll('.mini-tab').forEach(b => {
          b.classList.toggle('active', String(b.dataset.dtab).toLowerCase() === target);
        });
        document.querySelectorAll('.detail-section').forEach(s => {
          s.classList.toggle('active', String(s.dataset.dcontent).toLowerCase() === target);
        });
      }

      function openDetailAnggota(idAnggota) {
        const id = String(idAnggota || '').trim();
        if (!id) return;

        detailAnggotaId = id;

        const ang = (anggotaData || []).find(a => String(a.ID || a.id || '').trim() === id);
        const nama = ang ? (ang.Nama || ang.nama || '') : '';
        const hp   = ang ? (ang.HP || ang.hp || '') : '';
        const alamat = ang ? (ang.Alamat || ang.alamat || '') : '';

        document.getElementById('detailAnggotaTitle').textContent =
          \`Detail Anggota — \${nama || id}\`;
        document.getElementById('detailAnggotaSub').textContent =
          \`\${id}\${hp ? ' • ' + hp : ''}\${alamat ? ' • ' + alamat : ''}\`;

        // default tab ringkas
        setDetailTab('ringkas');

        // pastikan cache siap, lalu render detail
        loadSimpananCache(() => {
          loadAngsuranCache(() => {
            renderDetailAnggota(id);
            document.getElementById('modalDetailAnggota')?.classList.add('open');
          });
        });
      }

      function closeDetailAnggotaModal() {
        document.getElementById('modalDetailAnggota')?.classList.remove('open');
        detailAnggotaId = '';
      }

      function renderDetailAnggota(idAnggota) {
        const id = String(idAnggota || '').trim();

        // --- PINJAMAN anggota
        const pin = (pinjamanData || []).filter(p =>
          String(p['ID Anggota'] || p.idAnggota || '').trim() === id
        );

        // total plafon + outstanding
        const totalPinjaman = pin.reduce((acc, p) => acc + (Number(p.Plafon || p.plafon || 0) || 0), 0);
        const outstanding   = pin.reduce((acc, p) => acc + (Number(p.SisaPokok || p.sisaPokok || 0) || 0), 0);

        // kumpulkan semua id pinjaman anggota
        const pinIds = new Set(pin.map(p => String(p['ID Pinjaman'] || p.idPinjaman || '').trim()).filter(Boolean));

        // --- ANGSURAN anggota (berdasarkan id pinjaman)
        const angs = (angsuranData || []).filter(a => {
          const idPin = String(a['ID Pinjaman'] || a.idPinjaman || '').trim();
          return pinIds.has(idPin);
        });

        const totalAngsuran = angs.reduce((acc, a) => acc + (Number(a.Total || a.total || 0) || 0), 0);

        // --- SIMPANAN anggota
        const sim = (simpananData || []).filter(s =>
          String(s['ID Anggota'] || s.idAnggota || '').trim() === id
        );

        const totalSimpanan = sim.reduce((acc, s) => {
          const t = (s.Total != null || s.total != null)
            ? (Number(s.Total || s.total || 0) || 0)
            : ((Number(s.Wajib || s.wajib || 0) || 0) + (Number(s.Sukarela || s.sukarela || 0) || 0));
          return acc + t;
        }, 0);

        // --- isi ringkas
        document.getElementById('dTotalPinjaman').textContent = formatRupiah(totalPinjaman);
        document.getElementById('dOutstanding').textContent   = formatRupiah(outstanding);
        document.getElementById('dTotalAngsuran').textContent = formatRupiah(totalAngsuran);
        document.getElementById('dTotalSimpanan').textContent = formatRupiah(totalSimpanan);

        // --- render tabel pinjaman
        const tbPin = document.getElementById('dTblPinjaman');
        if (tbPin) {
          if (!pin.length) {
            tbPin.innerHTML = \`<tr><td colspan="5">Belum ada pinjaman.</td></tr>\`;
          } else {
            tbPin.innerHTML = pin.map(p => {
              const idPin = p['ID Pinjaman'] || p.idPinjaman || '-';
              const tgl   = formatDate(p.Tanggal || p.tanggal);
              const plaf  = Number(p.Plafon || p.plafon || 0) || 0;
              const st    = String(p.Status || p.status || '-');
              const sisa  = Number(p.SisaPokok || p.sisaPokok || 0) || 0;
              return \`
                <tr>
                  <td>\${idPin}</td>
                  <td>\${tgl}</td>
                  <td>\${formatRupiah(plaf)}</td>
                  <td>\${st}</td>
                  <td>\${formatRupiah(sisa)}</td>
                </tr>
              \`;
            }).join('');
          }
        }

        // --- render tabel angsuran
        const tbAng = document.getElementById('dTblAngsuran');
        if (tbAng) {
          if (!angs.length) {
            tbAng.innerHTML = \`<tr><td colspan="6">Belum ada angsuran.</td></tr>\`;
          } else {
            tbAng.innerHTML = angs.map(a => {
              const idPin = a['ID Pinjaman'] || a.idPinjaman || '-';
              return \`
                <tr>
                  <td>\${idPin}</td>
                  <td>\${formatDate(a.Tanggal || a.tanggal)}</td>
                  <td>\${formatRupiah(a.Pokok || a.pokok || 0)}</td>
                  <td>\${formatRupiah(a.Bunga || a.bunga || 0)}</td>
                  <td>\${formatRupiah(a.Denda || a.denda || 0)}</td>
                  <td>\${formatRupiah(a.Total || a.total || 0)}</td>
                </tr>
              \`;
            }).join('');
          }
        }

        // --- render tabel simpanan
        const tbSim = document.getElementById('dTblSimpanan');
        if (tbSim) {
          if (!sim.length) {
            tbSim.innerHTML = \`<tr><td colspan="4">Belum ada simpanan.</td></tr>\`;
          } else {
            tbSim.innerHTML = sim.map(s => {
              const wajib = Number(s.Wajib || s.wajib || 0) || 0;
              const suka  = Number(s.Sukarela || s.sukarela || 0) || 0;
              const total = (s.Total != null || s.total != null)
                ? (Number(s.Total || s.total || 0) || 0)
                : (wajib + suka);
              return \`
                <tr>
                  <td>\${formatDate(s.Tanggal || s.tanggal)}</td>
                  <td>\${formatRupiah(wajib)}</td>
                  <td>\${formatRupiah(suka)}</td>
                  <td>\${formatRupiah(total)}</td>
                </tr>
              \`;
            }).join('');
          }
        }
      }


      function filterAnggota() {
        renderAnggota();
      }

      function openAnggotaModal(id) {
        const backdrop = document.getElementById('modalAnggota');
        const title = document.getElementById('modalAnggotaTitle');
        const fId = document.getElementById('anggotaId');
        const fNama = document.getElementById('anggotaNama');
        const fHp = document.getElementById('anggotaHp');
        const fAlamat = document.getElementById('anggotaAlamat');
        const fTgl = document.getElementById('anggotaTglDaftar');
        const fStatus = document.getElementById('anggotaStatus');
        const fCatatan = document.getElementById('anggotaCatatan');

        if (id) {
          title.textContent = 'Edit Anggota';
          const found = anggotaData.find((a) => String(a.ID || a.id) === String(id));
          if (found) {
            fId.value = found.ID || found.id || '';
            fNama.value = found.Nama || found.nama || '';
            fHp.value = found.HP || found.hp || '';
            fAlamat.value = found.Alamat || found.alamat || '';
            fStatus.value = found.Status || found.status || 'AKTIF';
            fCatatan.value = found.Catatan || found.catatan || '';

            const tglVal = found.TglDaftar || found.tglDaftar;
            fTgl.value = tglVal ? toInputDate(tglVal) : '';
          }
        } else {
          title.textContent = 'Tambah Anggota';
          fId.value = '';
          fNama.value = '';
          fHp.value = '';
          fAlamat.value = '';
          fTgl.value = '';
          fStatus.value = 'AKTIF';
          fCatatan.value = '';
        }

        backdrop.classList.add('open');
      }

      function closeAnggotaModal() {
        document.getElementById('modalAnggota').classList.remove('open');
      }

      function submitAnggota(e) {
        e.preventDefault();
        const payload = {
          id: document.getElementById('anggotaId').value || '',
          nama: document.getElementById('anggotaNama').value || '',
          hp: document.getElementById('anggotaHp').value || '',
          alamat: document.getElementById('anggotaAlamat').value || '',
          tglDaftar: document.getElementById('anggotaTglDaftar').value || '',
          status: document.getElementById('anggotaStatus').value || 'AKTIF',
          catatan: document.getElementById('anggotaCatatan').value || ''
        };

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal menyimpan anggota.', 'error');
              return;
            }
            showToast(res.message, 'success');
            closeAnggotaModal();
            loadAnggota();
            loadDashboard();
          })
          .withFailureHandler((err) => {
            showToast('Gagal menyimpan anggota: ' + err.message, 'error');
          })
          .saveAnggota(payload);
      }

      function confirmDeleteAnggota(id) {
        if (!id) return;
        const ok = confirm('Yakin ingin menghapus anggota ' + id + ' ?');
        if (!ok) return;

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal menghapus anggota.', 'error');
              return;
            }
            showToast(res.message, 'success');
            loadAnggota();
            loadDashboard();
          })
          .withFailureHandler((err) => {
            showToast('Gagal menghapus anggota: ' + err.message, 'error');
          })
          .deleteAnggota(id);
      }

      /* PINJAMAN */
      function loadPinjaman() {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((json) => {
            console.log('[KSL] PINJAMAN JSON dari server:', json);

            let list = [];
            try {
              list = json ? JSON.parse(json) : [];
            } catch (e) {
              console.error('Gagal parse JSON pinjaman:', e);
              list = [];
            }

            pinjamanData = Array.isArray(list) ? list : [];

            // ✅ ambil tunggakan dulu, baru render
            loadTunggakanCache(() => {
              // inject info tunggakan ke tiap row pinjaman (non-destruktif)
              pinjamanData = (pinjamanData || []).map(p => {
                const idPin = String(p['ID Pinjaman'] || p.idPinjaman || '').trim();
                const extra = tunggakanMap[idPin] || {};
                return Object.assign({}, p, extra);
              });

              renderPinjaman();
              buildPinjamanDatalist();
            });
          })
          .withFailureHandler((err) => {
            const tbody = document.getElementById('tblPinjaman');
            if (tbody) {
              tbody.innerHTML =
                '<tr><td colspan="10">Gagal memuat data pinjaman: ' + err.message + '</td></tr>';
            }
          })
          .getPinjamanJsonForUi();
      }


      function loadSimpananCache(callback) {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((json) => {
            let list = [];
            try { list = json ? JSON.parse(json) : []; } catch(e){ list = []; }
            simpananData = Array.isArray(list) ? list : [];
            if (typeof callback === 'function') callback();
          })
          .withFailureHandler((err) => {
            console.warn('Gagal cache simpanan:', err);
            simpananData = [];
            if (typeof callback === 'function') callback();
          })
          .getSimpananJsonForUi();
      }

      function loadAngsuranCache(callback) {
        if (!google || !google.script) return;
        google.script.run
          .withSuccessHandler((json) => {
            let list = [];
            try { list = json ? JSON.parse(json) : []; } catch(e){ list = []; }
            angsuranData = Array.isArray(list) ? list : [];
            if (typeof callback === 'function') callback();
          })
          .withFailureHandler((err) => {
            console.warn('Gagal cache angsuran:', err);
            angsuranData = [];
            if (typeof callback === 'function') callback();
          })
          .getAngsuranJsonForUi();
      }

      function loadTunggakanCache(callback) {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((json) => {
            let map = {};
            try { map = json ? JSON.parse(json) : {}; } catch(e){ map = {}; }
            tunggakanMap = (map && typeof map === 'object') ? map : {};
            if (typeof callback === 'function') callback();
          })
          .withFailureHandler((err) => {
            console.warn('Gagal cache tunggakan:', err);
            tunggakanMap = {};
            if (typeof callback === 'function') callback();
          })
          .getTunggakanMapJsonForUi();
      }


      function renderPinjaman() {
        const tbody = document.getElementById('tblPinjaman');
        if (!tbody) return;

        if (!Array.isArray(pinjamanData) || pinjamanData.length === 0) {
          tbody.innerHTML = '<tr><td colspan="10">Belum ada data pinjaman.</td></tr>';
          return;
        }

        // helper lokal (biar patch ini berdiri sendiri)
        function toDateSafe_(v) {
          if (!v) return null;
          const d = (v instanceof Date) ? v : new Date(v);
          return isNaN(d) ? null : d;
        }

        function monthsDiff_(fromDate, toDate) {
          // hitung selisih bulan (rough, cukup untuk reminder)
          const y = toDate.getFullYear() - fromDate.getFullYear();
          const m = toDate.getMonth() - fromDate.getMonth();
          let diff = y * 12 + m;

          // kalau tanggal "hari ini" sudah melewati tanggal jatuh tempo bulanannya,
          // anggap sudah masuk bulan berjalan
          if (toDate.getDate() >= fromDate.getDate()) diff += 1;

          return Math.max(0, diff);
        }

        function calcTunggakan_(pin) {
          try {
            const status = String(pin.Status || pin.status || '').toUpperCase();
            if (status !== 'AKTIF') return 0;

            const tglPin = toDateSafe_(pin.Tanggal || pin.tanggal);
            const tenor  = Number(pin.Tenor || pin.tenor || 0) || 0;
            if (!tglPin || tenor <= 0) return 0;

            const now = new Date();

            // ✅ angsuran pertama = bulan SETELAH pencairan
            const startAngsuran = new Date(tglPin);
            startAngsuran.setMonth(startAngsuran.getMonth() + 1);

            // jika sekarang masih sebelum bulan angsuran pertama → belum nunggak
            if (now < startAngsuran) return 0;

            let expected = monthsDiff_(startAngsuran, now);
            if (expected > tenor) expected = tenor;


            const idPin = String(pin['ID Pinjaman'] || pin.idPinjaman || '').trim();
            if (!idPin) return 0;

            // jumlah angsuran yang sudah masuk (anggap 1 record = 1 bulan bayar)
            const paid = (Array.isArray(angsuranData) ? angsuranData : []).filter(a => {
              const x = String(a['ID Pinjaman'] || a.idPinjaman || '').trim();
              return x === idPin;
            }).length;

            const tunggakan = Math.max(0, expected - paid);
            return tunggakan;
          } catch (e) {
            console.warn('[KSL] calcTunggakan_ error:', e);
            return 0;
          }
        }

        let rows = '';
        pinjamanData.forEach((p, idx) => {
          try {
            const idPin = p['ID Pinjaman'] || p.idPinjaman || '';
            const idAng = p['ID Anggota'] || p.idAnggota || '';

            // tampilkan Nama (ID)
            const ang = (anggotaData || []).find(a =>
              String(a.ID || a.id || '').trim() === String(idAng).trim()
            );
            const namaAng = ang ? (ang.Nama || ang.nama || '') : '';
            const labelAnggota = namaAng ? \`\${namaAng} (\${idAng})\` : (idAng || '-');

            const tgl    = formatDate(p.Tanggal || p.tanggal);
            const plafon = p.Plafon || p.plafon || 0;
            const tenor  = p.Tenor || p.tenor || '';
            const bunga  = p.Bunga || p.bunga || 0;
            const jenis  = p.Jenis || p.jenis || '-';
            const status = String(p.Status || p.status || '');
            const sisa   = p.SisaPokok || p.sisaPokok || 0;

            const badgeClass =
              status === 'AKTIF' ? 'pill-status aktif'
              : status === 'LUNAS' ? 'pill-status'
              : 'pill-status nonaktif';

            // ✅ PATCH: prioritas data backend (hasil trigger/cache), fallback ke hitung frontend
            const stUp = String(status || '').toUpperCase();

            // backend fields (sesuaikan dengan field yang kamu kirim dari server)
            const overdueCountBackend = Number(
              p.OverdueCount ?? p.overdueCount ?? p.TunggakanBulan ?? p.tunggakanBulan ?? 0
            ) || 0;

            // fallback kalau backend belum ada
            const tunggakan = overdueCountBackend > 0 ? overdueCountBackend : calcTunggakan_(p);

            let flagTunggakan = '';
            if (stUp === 'AKTIF' && tunggakan > 0) {
              flagTunggakan =
                ' <span class="pill-status tunggak" title="Tunggakan terdeteksi">' +
                '⚠️ TUNGGAK ' + tunggakan + 'x' +
                '</span>';
            }


            rows += \`
              <tr>
                <td>\${idPin}</td>
                <td>\${labelAnggota}</td>
                <td>\${tgl}</td>
                <td>\${formatRupiah(plafon)}</td>
                <td>\${tenor}</td>
                <td>\${bunga}%</td>
                <td>\${jenis}</td>
                <td><span class="\${badgeClass}">\${status || '-'}</span>\${flagTunggakan}</td>
                <td>\${formatRupiah(sisa)}</td>
                <td>
                  <div class="flex">
                    <button class="btn btn-primary btn-sm"
                            \${status === 'LUNAS' ? 'disabled' : ''}
                            onclick="quickBayarPinjaman('\${idPin}')">
                      Bayar
                    </button>
                    <button class="btn btn-outline btn-sm" onclick="openPinjamanModal('\${idPin}')">Edit</button>
                    <button class="btn btn-danger btn-sm" onclick="confirmDeletePinjaman('\${idPin}')">Hapus</button>
                  </div>
                </td>
              </tr>
            \`;
          } catch (e) {
            console.error('[KSL] renderPinjaman error row', idx, e, p);
          }
        });

        tbody.innerHTML = rows || '<tr><td colspan="10">Belum ada data pinjaman.</td></tr>';
      }




      function quickBayarPinjaman(idPinjaman) {
        const idPin = String(idPinjaman || '').trim();
        if (!idPin) return;

        // pindah tab + buka modal
        try { setTab('angsuran'); } catch (e) {}
        const modal = document.getElementById('modalAngsuran');
        if (!modal) {
          showToast('Modal Angsuran belum ada / id="modalAngsuran" belum dibuat.', 'error');
          return;
        }
        modal.classList.add('open');

        // isi ID pinjaman pakai label
        const fIdPin = document.getElementById('angsuranIdPinjaman');
        if (fIdPin) fIdPin.value = getLabelPinjaman(idPin);

        // tanggal default hari ini
        const fTgl = document.getElementById('angsuranTanggal');
        if (fTgl && !fTgl.value) fTgl.value = new Date().toISOString().slice(0,10);

        // ✅ AUTO HITUNG POKOK + BUNGA sesuai metode
        const pin = (pinjamanData || []).find(p =>
          String(p['ID Pinjaman'] || p.idPinjaman || '').trim() === idPin
        );

        if (pin) {
          const plafon    = Number(pin.Plafon || pin.plafon || 0) || 0;
          const tenor     = Number(pin.Tenor || pin.tenor || 0) || 0;           // bulan
          const rate      = Number(pin.Bunga || pin.bunga || 0) || 0;           // % per bulan
          const sisaPokok = Number(pin.SisaPokok || pin.sisaPokok || 0) || 0;
          const metode    = String(pin.MetodeBunga || pin.metodeBunga || 'FLAT').toUpperCase();

          const calc = calcAngsuranByMetode_({ plafon, tenor, rate, sisaPokok, metode });

          const fPokok = document.getElementById('angsuranPokok');
          const fBunga = document.getElementById('angsuranBunga');
          const fDenda = document.getElementById('angsuranDenda');

          if (fPokok) fPokok.value = formatNumberSeparator(String(calc.pokok || 0));
          if (fBunga) fBunga.value = formatNumberSeparator(String(calc.bunga || 0));
          if (fDenda) fDenda.value = ''; // default kosong
        }

        // fokus pokok
        const fPokok = document.getElementById('angsuranPokok');
        if (fPokok) fPokok.focus();
      }

      /**
       * ✅ Kalkulator pokok/bunga untuk Bayar Cepat
       * - rate = % per bulan
       */
      function calcAngsuranByMetode_({ plafon, tenor, rate, sisaPokok, metode }) {
        const P = Math.max(0, Number(plafon || 0));
        const n = Math.max(1, Number(tenor || 1));
        const r = Math.max(0, Number(rate || 0)) / 100; // per bulan
        const sisa = Math.max(0, Number(sisaPokok || 0));

        // fallback aman
        if (!P || !n || !sisa) return { pokok: 0, bunga: 0, total: 0 };

        // pokok flat per bulan
        const pokokFlat = Math.ceil(P / n);
        const pokok = Math.min(pokokFlat, sisa);

        if (metode === 'EFEKTIF') {
          const bunga = Math.round(sisa * r);
          return { pokok, bunga, total: pokok + bunga };
        }

        if (metode === 'ANUITAS') {
          // PMT = P * r / (1 - (1+r)^-n)
          // (pakai P original agar cicilan stabil, bunga dihitung dari sisa)
          if (r <= 0) {
            // tanpa bunga
            const pok = Math.min(Math.ceil(P / n), sisa);
            return { pokok: pok, bunga: 0, total: pok };
          }

          const pmt = Math.round((P * r) / (1 - Math.pow(1 + r, -n)));
          const bunga = Math.round(sisa * r);
          const pokokAnuitas = Math.max(0, Math.min(sisa, pmt - bunga));
          return { pokok: pokokAnuitas, bunga, total: pokokAnuitas + bunga };
        }

        // default FLAT
        const bunga = Math.round(pokok * r);
        return { pokok, bunga, total: pokok + bunga };
      }


      // helper: bikin label "ID — Nama" berdasarkan pinjamanData + anggotaData
      function getLabelPinjaman(idPin) {
        const pin = (pinjamanData || []).find(p =>
          String(p['ID Pinjaman'] || p.idPinjaman || '').trim() === String(idPin).trim()
        );
        if (!pin) return idPin;

        const idAng = String(pin['ID Anggota'] || pin.idAnggota || '').trim();
        const ang = (anggotaData || []).find(a =>
          String(a.ID || a.id || '').trim() === idAng
        );
        const nama = ang ? String(ang.Nama || ang.nama || '').trim() : '';

        return \`\${idPin}\${nama ? ' — ' + nama : ''}\`;
      }


      function openPinjamanModal(idPinjaman) {
        const backdrop = document.getElementById('modalPinjaman');
        const title = document.getElementById('modalPinjamanTitle');

        const fId = document.getElementById('pinjamanId');
        const fIdAng = document.getElementById('pinjamanIdAnggota');
        const fTgl = document.getElementById('pinjamanTanggal');
        const fPlafon = document.getElementById('pinjamanPlafon');
        const fTenor = document.getElementById('pinjamanTenor');
        const fBunga = document.getElementById('pinjamanBunga');
        const fJenis = document.getElementById('pinjamanJenis');
        const fStatus = document.getElementById('pinjamanStatus');

        // ✅ TAMBAH INI
        const fMetode = document.getElementById('pinjamanMetodeBunga'); // dropdown metode bunga

        if (idPinjaman) {
          title.textContent = 'Edit Pinjaman';
          const found = pinjamanData.find(
            (p) => String(p['ID Pinjaman'] || p.idPinjaman) === String(idPinjaman)
          );

          if (found) {
            fId.value = found['ID Pinjaman'] || found.idPinjaman || '';

            // ✅ tampilkan label datalist (ID — Nama (HP))
            const idAng = found['ID Anggota'] || found.idAnggota || '';
            const ang = (anggotaData || []).find(a => String(a.ID || a.id) === String(idAng));
            const nama = ang ? (ang.Nama || ang.nama || '') : '';
            const hp   = ang ? (ang.HP || ang.hp || '') : '';
            fIdAng.value = \`\${idAng} — \${nama}\${hp ? ' (' + hp + ')' : ''}\`.trim();

            // ✅ tampilkan separator saat edit
            fPlafon.value = formatNumberSeparator(String(found.Plafon || found.plafon || 0));
            fTenor.value  = formatNumberSeparator(String(found.Tenor || found.tenor || ''));
            fBunga.value  = formatNumberSeparator(String(found.Bunga || found.bunga || 0));

            fJenis.value = found.Jenis || found.jenis || 'REGULER';
            fStatus.value = found.Status || found.status || 'AKTIF';

            // ✅ TAMBAH INI: isi metode saat edit
            if (fMetode) {
              fMetode.value = String(found.MetodeBunga || found.metodeBunga || 'FLAT').toUpperCase();
            }

            const tglVal = found.Tanggal || found.tanggal;
            fTgl.value = tglVal ? toInputDate(tglVal) : '';

          }
        } else {
          title.textContent = 'Tambah Pinjaman';
          fId.value = '';
          fIdAng.value = '';
          fTgl.value = new Date().toISOString().slice(0,10);
          fPlafon.value = '';
          fTenor.value = '';
          fBunga.value = '';
          fJenis.value = 'REGULER';
          fStatus.value = 'AKTIF';

          // ✅ TAMBAH INI: default metode saat tambah
          if (fMetode) fMetode.value = 'FLAT';
        }

        // PATCH: reset preview jadwal setiap buka modal
        const wrap = document.getElementById('jadwalPreviewWrap');
        const tbod = document.getElementById('tbodyJadwalPreview');
        if (wrap) wrap.style.display = 'none';
        if (tbod) tbod.innerHTML = \`<tr><td colspan="5">Klik "📆 Preview Jadwal" untuk melihat simulasi.</td></tr>\`;



        backdrop.classList.add('open');
      }



      function closePinjamanModal() {
        const backdrop = document.getElementById('modalPinjaman');
        const modal = document.querySelector('#modalPinjaman .modal');
        if (modal) modal.classList.remove('modal-wide'); // ✅ BALIK NORMAL

        const wrap = document.getElementById('jadwalPreviewWrap');
        const tbod = document.getElementById('tbodyJadwalPreview');
        if (wrap) wrap.style.display = 'none';
        if (tbod) tbod.innerHTML = \`<tr><td colspan="5">Klik "📆 Preview Jadwal" untuk melihat simulasi.</td></tr>\`;

        if (backdrop) backdrop.classList.remove('open');
      }

      function submitPinjaman(e) {
        e.preventDefault();

        const payload = {
          idPinjaman: document.getElementById('pinjamanId').value || '',

          // 🔥 FIX UTAMA (datalist → ambil ID saja)
          idAnggota: (document.getElementById('pinjamanIdAnggota').value || '')
            .split('—')[0]
            .trim(),

          tanggal: document.getElementById('pinjamanTanggal').value || '',

          // separator → angka murni
          plafon: parseNumberSeparator(document.getElementById('pinjamanPlafon').value || ''),
          tenor:  parseNumberSeparator(document.getElementById('pinjamanTenor').value || ''),
          bunga:  parseNumberSeparator(document.getElementById('pinjamanBunga').value || ''),

          // ✅ TAMBAHKAN BARIS INI
          metodeBunga: document.getElementById('pinjamanMetodeBunga')?.value || 'FLAT',

          jenis: document.getElementById('pinjamanJenis').value || 'REGULER',
          status: document.getElementById('pinjamanStatus').value || 'AKTIF'
        };

        // ✅ Validasi ID Anggota
        if (!payload.idAnggota) {
          showToast('ID Anggota tidak valid. Pilih dari daftar (datalist).', 'error');
          return;
        }

        // (opsional tapi disarankan)
        if (!payload.metodeBunga) {
          showToast('Metode bunga wajib dipilih.', 'error');
          return;
        }

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal menyimpan pinjaman.', 'error');
              return;
            }
            showToast(res.message, 'success');
            closePinjamanModal();
            loadPinjaman();
            loadDashboard();
          })
          .withFailureHandler((err) => {
            showToast('Gagal menyimpan pinjaman: ' + err.message, 'error');
          })
          .savePinjaman(payload);
      }

      function confirmDeletePinjaman(id) {
        if (!id) return;
        const ok = confirm('Yakin ingin menghapus pinjaman ' + id + ' ?');
        if (!ok) return;
        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal menghapus pinjaman.', 'error');
              return;
            }
            showToast(res.message, 'success');
            loadPinjaman();
            loadDashboard();
          })
          .withFailureHandler((err) => {
            showToast('Gagal menghapus pinjaman: ' + err.message, 'error');
          })
          .deletePinjaman(id);
      }

      function openAngsuranModal() {
        const modal = document.getElementById('modalAngsuran');
        if (!modal) {
          showToast('Modal angsuran belum tersedia.', 'error');
          return;
        }
        modal.classList.add('open');
      }

      function closeAngsuranModal() {
        document.getElementById('modalAngsuran')?.classList.remove('open');
      }


      function openSimpananModal() {
        const el = document.getElementById('modalSimpanan');
        if (!el) { showToast('modalSimpanan tidak ditemukan. Cek HTML id="modalSimpanan"', 'error'); return; }

        resetSimpananForm();
        el.classList.add('open');

        // isi tanggal hari ini default
        const tgl = document.getElementById('simpananTanggal');
        if (tgl && !tgl.value) tgl.value = new Date().toISOString().slice(0,10);
      }

      function closeSimpananModal() {
        const modal = document.getElementById('modalSimpanan');
        if (modal) modal.classList.remove('open');

        // 🔥 RESET FIELD SETELAH MODAL DITUTUP
        resetSimpananForm();
}


      function resetSimpananForm() {
        const fId = document.getElementById('simpananIdAnggota');
        const fTg = document.getElementById('simpananTanggal');
        const fW  = document.getElementById('simpananWajib');
        const fS  = document.getElementById('simpananSukarela');

        if (fId) fId.value = '';
        if (fW)  fW.value = '';
        if (fS)  fS.value = '';

        // default tanggal hari ini
        if (fTg) fTg.value = new Date().toISOString().slice(0, 10);
      }

      /** LOAD ANGSURAN */
      function loadAngsuran() {
        if (!google || !google.script) return;
        google.script.run
          .withSuccessHandler((json) => {
            let list = [];
            try { list = json ? JSON.parse(json) : []; } catch(e){ list = []; }
            renderAngsuran(list);
          })
          .withFailureHandler((err) => {
            const tbody = document.getElementById('tblAngsuran');
            if (tbody) tbody.innerHTML = \`<tr><td colspan="7">Gagal memuat angsuran: \${err.message}</td></tr>\`;
          })
          .getAngsuranJsonForUi();
      }

      function renderAngsuran(list) {
        const tbody = document.getElementById('tblAngsuran');
        if (!tbody) return;

        if (!Array.isArray(list) || !list.length) {
          tbody.innerHTML = \`<tr><td colspan="7">Belum ada data angsuran.</td></tr>\`;
          return;
        }

        tbody.innerHTML = list.map(a => {
          const idPin = String(a['ID Pinjaman'] || a.idPinjaman || '').trim();

          // ✅ cari pinjaman -> dapatkan ID Anggota
          const pin = (pinjamanData || []).find(p =>
            String(p['ID Pinjaman'] || p.idPinjaman || '').trim() === idPin
          );
          const idAng = pin ? String(pin['ID Anggota'] || pin.idAnggota || '').trim() : '';

          // ✅ cari anggota -> dapatkan Nama
          const ang = (anggotaData || []).find(x =>
            String(x.ID || x.id || '').trim() === idAng
          );
          const nama = ang ? String(ang.Nama || ang.nama || '').trim() : '';

          const labelPin = \`\${idPin}\${nama ? ' — ' + nama : ''}\`;

          return \`
            <tr>
              <td>\${labelPin || '-'}</td>
              <td>\${formatDate(a.Tanggal || a.tanggal)}</td>
              <td>\${formatRupiah(a.Pokok || a.pokok || 0)}</td>
              <td>\${formatRupiah(a.Bunga || a.bunga || 0)}</td>
              <td>\${formatRupiah(a.Denda || a.denda || 0)}</td>
              <td>\${formatRupiah(a.Total || a.total || 0)}</td>
              <td>\${formatRupiah(a.SisaPokok || a.sisaPokok || 0)}</td>
            </tr>
          \`;
        }).join('');
      }


      function submitAngsuran(e) {
        e.preventDefault();

        const payload = {
          idPinjaman: (document.getElementById('angsuranIdPinjaman').value || '')
            .split('—')[0].trim(),
          tanggal: document.getElementById('angsuranTanggal').value || '',
          pokok: parseNumberSeparator(document.getElementById('angsuranPokok').value || ''),
          bunga: parseNumberSeparator(document.getElementById('angsuranBunga').value || ''),
          denda: parseNumberSeparator(document.getElementById('angsuranDenda').value || '')
        };

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal simpan angsuran.', 'error');
              return;
            }

            showToast(res.message, 'success');
            closeAngsuranModal();

            loadAngsuran();
            loadPinjaman();
            loadDashboard();

            // ✅ TARUH DI SINI (PATCH DETAIL ANGGOTA)
            loadAngsuranCache(() => {
              if (detailAnggotaId) {
                renderDetailAnggota(detailAnggotaId);
              }
            });
          })
          .withFailureHandler((err) =>
            showToast('Gagal simpan angsuran: ' + err.message, 'error')
          )
          .saveAngsuran(payload);
      }


      /** LOAD SIMPANAN */
      function loadSimpanan() {
        if (!google || !google.script) return;
        google.script.run
          .withSuccessHandler((json) => {
            let list = [];
            try { list = json ? JSON.parse(json) : []; } catch(e){ list = []; }
            renderSimpanan(list);
          })
          .withFailureHandler((err) => {
            const tbody = document.getElementById('tblSimpanan');
            if (tbody) tbody.innerHTML = \`<tr><td colspan="5">Gagal memuat simpanan: \${err.message}</td></tr>\`;
          })
          .getSimpananJsonForUi();
      }

      function renderSimpanan(list) {
        const tbody = document.getElementById('tblSimpanan');
        if (!tbody) return;

        if (!Array.isArray(list) || !list.length) {
          tbody.innerHTML = \`<tr><td colspan="5">Belum ada data simpanan.</td></tr>\`;
          return;
        }

        tbody.innerHTML = list.map(s => {
          const idAng = String(s['ID Anggota'] || s.idAnggota || '').trim();

          const ang = (anggotaData || []).find(a =>
            String(a.ID || a.id || '').trim() === idAng
          );
          const nama = ang ? String(ang.Nama || ang.nama || '').trim() : '';

          const wajib = Number(s.Wajib || s.wajib || 0) || 0;
          const suka  = Number(s.Sukarela || s.sukarela || 0) || 0;
          const total = (s.Total != null || s.total != null)
            ? (Number(s.Total || s.total || 0) || 0)
            : (wajib + suka);

          return \`
            <tr>
              <td>\${idAng}\${nama ? ' — ' + nama : ''}</td>
              <td>\${formatDate(s.Tanggal || s.tanggal)}</td>
              <td>\${formatRupiah(wajib)}</td>
              <td>\${formatRupiah(suka)}</td>
              <td>\${formatRupiah(total)}</td>
            </tr>
          \`;
        }).join('');
      }


      function submitSimpanan(e) {
        e.preventDefault();

        // kalau datalist kamu pakai format "AG-0001 — Nama (HP)" -> ambil ID nya aja
        const raw = document.getElementById('simpananIdAnggota').value || '';
        const idAnggota = raw.split('—')[0].trim();

        const payload = {
          idAnggota,
          tanggal: document.getElementById('simpananTanggal').value || '',
          wajib: parseNumberSeparator(document.getElementById('simpananWajib').value || ''),
          sukarela: parseNumberSeparator(document.getElementById('simpananSukarela').value || '')
        };

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal menyimpan simpanan', 'error');
              return;
            }

            showToast(res.message || 'Simpanan tersimpan', 'success');
            closeSimpananModal();

            loadSimpanan();
            loadDashboard();

            // refresh total simpanan di tab anggota
            loadSimpananCache(() => {
              renderAnggota();
            });
          })
          .withFailureHandler((err) => {
            showToast('Gagal menyimpan simpanan: ' + err.message, 'error');
          })
          .saveSimpanan(payload);
      }


      /** LAPORAN */
      function loadLaporan() {
        if (!google || !google.script) return;
        google.script.run
          .withSuccessHandler((res) => {
            document.getElementById('lapPencairan').textContent = formatRupiah(res.totalPencairan || 0);
            document.getElementById('lapAngsuran').textContent = formatRupiah(res.totalAngsuran || 0);
            document.getElementById('lapSimpanan').textContent = formatRupiah(res.totalSimpanan || 0);
            document.getElementById('lapOutstanding').textContent = formatRupiah(res.totalOutstanding || 0);
          })
          .withFailureHandler((err) => showToast('Gagal memuat laporan: ' + err.message, 'error'))
          .getLaporanRingkas();
      }

      /* Helpers */
      function formatRupiah(val) {
        const num = Number(val || 0);
        if (isNaN(num)) return 'Rp0';
        return (
          'Rp' +
          num
            .toFixed(0)
            .replace(/\\B(?=(\\d{3})+(?!\\d))/g, '.')
        );
      }

      function formatDate(value) {
        if (!value) return '-';
        const d = value instanceof Date ? value : new Date(value);
        if (isNaN(d)) return '-';
        const dd = String(d.getDate()).padStart(2, '0');
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        const yy = d.getFullYear();
        return dd + '/' + mm + '/' + yy;
      }

      function toInputDate(value) {
        if (!value) return '';
        const d = value instanceof Date ? value : new Date(value);
        if (isNaN(d)) return '';
        const dd = String(d.getDate()).padStart(2, '0');
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        const yy = d.getFullYear();
        return yy + '-' + mm + '-' + dd;
      }

      function fromInputDate(val) {
        if (!val) return null;
        const parts = val.split('-');
        if (parts.length !== 3) return null;
        const y = Number(parts[0]);
        const m = Number(parts[1]) - 1;
        const d = Number(parts[2]);
        const dt = new Date(y, m, d);
        if (isNaN(dt)) return null;
        return dt;
      }

      /* ==========================
        KSL MONEY FORMATTER (GLOBAL)
        ========================== */
      function formatNumberSeparator(value) {
        const num = String(value || '').replace(/[^\\d]/g, '');
        if (!num) return '';
        return num.replace(/\\B(?=(\\d{3})+(?!\\d))/g, '.');
      }

      function parseNumberSeparator(value) {
        return Number(String(value || '').replace(/[^\\d]/g, '')) || 0;
      }

      // ✅ Auto format untuk SEMUA input yang punya class="money"
      document.addEventListener('input', function (e) {
        if (!e.target.classList.contains('money')) return;

        const cursorPos = e.target.selectionStart;
        const beforeLen = e.target.value.length;

        e.target.value = formatNumberSeparator(e.target.value);

        const afterLen = e.target.value.length;
        e.target.selectionEnd = cursorPos + (afterLen - beforeLen);
      });

      function isPinjamanLunas(idPin) {
        const pin = (pinjamanData || []).find(p =>
          String(p['ID Pinjaman'] || p.idPinjaman || '').trim() === String(idPin || '').trim()
        );
        if (!pin) return false;
        const st = String(pin.Status || pin.status || '').trim().toUpperCase();
        return st === 'LUNAS';
      }

      /************************************
       * 📆 PREVIEW JADWAL ANGSURAN (PATCH)
       * - FLAT: pokok tetap, bunga = pokok * rate
       * - EFEKTIF: pokok tetap, bunga = sisa * rate
       * - ANUITAS: cicilan total tetap (PMT), bunga = sisa * rate
       ************************************/
      function previewJadwalPinjaman() {
      // ✅ PERLEBAR MODAL saat preview
      const modal = document.querySelector('#modalPinjaman .modal');
      if (modal) modal.classList.add('modal-wide');

      const wrap  = document.getElementById('jadwalPreviewWrap');
      const tbody = document.getElementById('tbodyJadwalPreview');
      if (!wrap || !tbody) {
        showToast('Elemen preview jadwal belum ditemukan.', 'error');
        return;
      }

      const plafon = parseNumberSeparator(document.getElementById('pinjamanPlafon')?.value || '');
      const tenor  = Number(document.getElementById('pinjamanTenor')?.value || 0) || 0;
      const bunga  = Number(document.getElementById('pinjamanBunga')?.value || 0) || 0;
      const metode = String(document.getElementById('pinjamanMetodeBunga')?.value || 'FLAT').toUpperCase();

      if (!plafon || plafon <= 0) return showToast('Plafon harus diisi dulu untuk preview jadwal.', 'error');
      if (!tenor  || tenor  <= 0) return showToast('Tenor harus diisi dulu untuk preview jadwal.', 'error');
      if (bunga < 0) return showToast('Bunga tidak valid.', 'error');

      const jadwal = buildJadwalAngsuran_({ plafon, tenor, ratePct: bunga, metode });

      wrap.style.display = 'block';

      if (!jadwal || !jadwal.length) {
        tbody.innerHTML = \`<tr><td colspan="5">Jadwal tidak bisa dibuat.</td></tr>\`;
        return;
      }

      tbody.innerHTML = jadwal.map(r => \`
        <tr>
          <td>\${r.bulan}</td>
          <td>\${formatRupiah(r.pokok)}</td>
          <td>\${formatRupiah(r.bunga)}</td>
          <td>\${formatRupiah(r.total)}</td>
          <td>\${formatRupiah(r.sisa)}</td>
        </tr>
      \`).join('');

      // ✅ opsional: scroll ke area preview biar langsung terlihat
      setTimeout(() => {
        wrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 50);
    }


      // generator jadwal (angka dibulatkan ke rupiah)
      function buildJadwalAngsuran_({ plafon, tenor, ratePct, metode }) {
        const P = Math.max(0, Number(plafon || 0));
        const n = Math.max(1, Number(tenor || 1));
        const r = Math.max(0, Number(ratePct || 0)) / 100; // per bulan

        let sisa = P;
        const out = [];

        // pokok default per bulan (dipakai FLAT & EFEKTIF)
        const pokokFlat = Math.ceil(P / n);

        // anuitas: PMT tetap
        let pmt = 0;
        if (metode === 'ANUITAS') {
          if (r <= 0) {
            pmt = Math.ceil(P / n);
          } else {
            pmt = Math.round((P * r) / (1 - Math.pow(1 + r, -n)));
          }
        }

        for (let i = 1; i <= n; i++) {
          if (sisa <= 0) break;

          let pokok = 0;
          let bunga = 0;

          if (metode === 'EFEKTIF') {
            pokok = Math.min(pokokFlat, sisa);
            bunga = Math.round(sisa * r);
          } else if (metode === 'ANUITAS') {
            bunga = Math.round(sisa * r);
            pokok = Math.max(0, Math.min(sisa, pmt - bunga));
            // kalau karena rounding pokok jadi 0 (jarang), paksa minimal 1 rupiah biar bergerak
            if (pokok === 0 && sisa > 0) pokok = Math.min(1, sisa);
          } else {
            // default FLAT (konsisten dengan quickBayarPinjaman kamu)
            pokok = Math.min(pokokFlat, sisa);
            bunga = Math.round(pokok * r);
          }

          const total = Math.max(0, Math.round(pokok + bunga));
          sisa = Math.max(0, Math.round(sisa - pokok));

          out.push({
            bulan: i,
            pokok,
            bunga,
            total,
            sisa
          });
        }

        return out;
      }
      /************************************
       * PATCH: AUTO FLAG + REMINDER UI
       * - Tidak mengubah fungsi existing
       * - Auto apply flag (backend) saat awal load (sekali)
       ************************************/
      let __flagAppliedOnce = false;

      function refreshTunggakanUi() {
        // refresh cache tunggakan lalu render ulang tabel pinjaman
        loadTunggakanCache(() => {
          pinjamanData = (pinjamanData || []).map(p => {
            const idPin = String(p['ID Pinjaman'] || p.idPinjaman || '').trim();
            const extra = tunggakanMap[idPin] || {};
            return Object.assign({}, p, extra);
          });
          renderPinjaman();
          showToast('Tunggakan diperbarui.', 'success');
        });
      }

      /**
       * Auto apply flag tunggakan ke sheet (backend)
       * - hanya jalan sekali per page load
       * - aman kalau backend belum dipasang: akan fail tapi tidak mematikan UI
       */
      function autoApplyFlagTunggakanOnce_() {
        if (__flagAppliedOnce) return;
        __flagAppliedOnce = true;

        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((res) => {
            // setelah backend apply flag, refresh cache tunggakan untuk UI
            refreshTunggakanUi();
          })
          .withFailureHandler((err) => {
            // kalau fungsi backend belum ada, UI tetap jalan normal
            console.warn('[KSL] applyFlagTunggakanKeSheetPinjaman gagal/ belum ada:', err);
          })
          .applyFlagTunggakanKeSheetPinjaman();
      }

      function setupTriggerTunggakanUi() {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal membuat trigger.', 'error');
              return;
            }
            showToast(res.message || 'Trigger harian aktif.', 'success');
          })
          .withFailureHandler((err) => showToast('Gagal membuat trigger: ' + err.message, 'error'))
          .setupDailyTunggakanTrigger(); // ✅ fungsi backend
      }

      function checkTriggerTunggakanUi() {
        if (!google || !google.script) return;

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal cek trigger.', 'error');
              return;
            }
            showToast(res.message || 'Status trigger OK.', 'success');
          })
          .withFailureHandler((err) => showToast('Gagal cek trigger: ' + err.message, 'error'))
          .getDailyTunggakanTriggerStatus(); // ✅ fungsi backend
      }

      function removeTriggerTunggakanUi() {
        const ok = confirm('Matikan trigger harian tunggakan?');
        if (!ok) return;

        google.script.run
          .withSuccessHandler((res) => {
            if (!res || !res.success) {
              showToast((res && res.message) || 'Gagal mematikan trigger.', 'error');
              return;
            }
            showToast(res.message || 'Trigger dimatikan.', 'success');
          })
          .withFailureHandler((err) => showToast('Gagal mematikan trigger: ' + err.message, 'error'))
          .removeDailyTunggakanTrigger(); // ✅ fungsi backend
      }



    </script>

</body>
</html>


`;
