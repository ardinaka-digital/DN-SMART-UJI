// =====================================================================
// FILE 1 (TAHAP 1) : Code.gs
// FUNGSI           : Router doGet, include bersarang, LockService,
//                    PropertiesService, & hitung ukuran folder Drive
// =====================================================================

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('DN Smart — Digital Notaris Smart')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Mendukung include bersarang jika nanti file HTML dipecah lagi (misal 1_Input_Order_2.html)
 */
function include(filename) {
  return HtmlService.createTemplateFromFile(filename).evaluate().getContent();
}

function getScriptProp(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

function setScriptProp(key, val) {
  PropertiesService.getScriptProperties().setProperty(key, String(val));
}

/**
 * Verifikasi password login user aktif terhadap database (Owner & Staf).
 */
function verifySessionPassword_(session, plainPassword) {
  const pw = String(plainPassword || '');
  if (!pw) throw new Error('Password masuk wajib diisi untuk konfirmasi.');
  if (!session || !session.notarisId) throw new Error('Sesi tidak valid. Silakan login ulang.');
  const targetHash = hashPassword(pw);
  if (!session.isOwner && session.dbMasterId) {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sStaff = ensureStaffUsersSheet(masterSS);
    const sRows = sStaff.getDataRange().getValues();
    for (let i = 1; i < sRows.length; i++) {
      if (String(sRows[i][0]) === String(session.notarisId)) {
        if (String(sRows[i][3]) !== targetHash) throw new Error('Password masuk salah. Aksi dibatalkan.');
        return true;
      }
    }
  }
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (!authDbId) throw new Error('Database autentikasi tidak ditemukan.');
  const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(session.notarisId)) {
      if (String(rows[i][3]) !== targetHash) throw new Error('Password masuk salah. Aksi dibatalkan.');
      return true;
    }
  }
  throw new Error('Akun pengguna tidak ditemukan.');
}

function verifyCurrentPasswordGAS(token, plainPassword) {
  const session = getSessionFromToken(token);
  verifySessionPassword_(session, plainPassword);
  return { success: true };
}

function hashPassword(plainText) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(plainText || ''));
  return rawHash.map(b => ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2)).join('');
}

function getSessionFromToken(token) {
  if (!token) throw new Error('Sesi tidak ditemukan. Silakan login ulang.');
  const raw = CacheService.getScriptCache().get('SESI_' + token);
  if (!raw) throw new Error('Sesi sudah habis. Silakan login kembali.');
  return JSON.parse(raw);
}

function runWithLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menghitung total ukuran seluruh file (byte) di dalam folder beserta subfoldernya
 */
function hitungUkuranFolderBytes(folder) {
  let total = 0;
  const files = folder.getFiles();
  while (files.hasNext()) {
    total += files.next().getSize();
  }
  const subs = folder.getFolders();
  while (subs.hasNext()) {
    total += hitungUkuranFolderBytes(subs.next());
  }
  return total;
}

function formatUkuranMemori(bytes) {
  const mb = bytes / (1024 * 1024);
  if (mb >= 1024) {
    return (mb / 1024).toFixed(2) + ' GB';
  }
  return mb.toFixed(2) + ' MB';
}

/**
 * Helper internal aman untuk mencatat log aktivitas ke DB_LOGS -> Activity_Logs
 * Tidak akan menggagalkan transaksi utama bila sheet log sedang sibuk.
 */
function appendActivityLog_(session, orderId, action, note) {
  try {
    if (!session || !session.dbLogsId) return false;
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.insertSheet('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
      sLogs.setFrozenRows(1);
    } else if (sLogs.getLastRow() === 0) {
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
      sLogs.setFrozenRows(1);
    }
    const actorName = String(session.namaNotaris || session.nama || session.username || 'User').trim();
    const actorUser = String(session.username || '').trim();
    const actorLabel = actorUser ? (actorName + ' (@' + actorUser + ')') : actorName;
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    const logId = 'LOG-' + Date.now() + '-' + Math.floor(Math.random() * 100);
    sLogs.appendRow([
      logId,
      String(orderId || '-').trim() || '-',
      nowTs,
      actorLabel,
      String(action || 'AKTIVITAS').trim(),
      String(note || '').trim()
    ]);
    return true;
  } catch (e) {
    return false;
  }
}

/**
 * RPC endpoint untuk mencatat aktivitas frontend (preview, download, cetak TT/PDF, dll.)
 */
function logUserActivityGAS(token, orderId, action, note) {
  const session = getSessionFromToken(token);
  const ok = appendActivityLog_(session, orderId, action, note);
  return { success: ok };
}

/**
 * Memastikan sheet Register_Config & Register_Void_Queue tersedia di DB_MASTER.
 * Mendukung penomoran terpisah PPAT (reset per YYYY-MM) & NOTARIS (abadi/ALL),
 * serta opsi pemisahan per akta_type (AJB, APHT, SKMHT, dll.).
 */
function ensureRegisterSheets_(masterSS) {
  let sCfg = masterSS.getSheetByName('Register_Config');
  if (!sCfg) {
    sCfg = masterSS.insertSheet('Register_Config');
    sCfg.getRange(1, 1, 1, 5).setValues([[
      'reg_type', 'akta_type', 'reg_period', 'last_number', 'updated_at'
    ]]);
    sCfg.setFrozenRows(1);
  }
  let sVoid = masterSS.getSheetByName('Register_Void_Queue');
  if (!sVoid) {
    sVoid = masterSS.insertSheet('Register_Void_Queue');
    sVoid.getRange(1, 1, 1, 8).setValues([[
      'void_id', 'reg_type', 'akta_type', 'reg_period', 'reg_number', 'deleted_order_id', 'status', 'created_at'
    ]]);
    sVoid.setFrozenRows(1);
  }
  return { sCfg: sCfg, sVoid: sVoid };
}

/**
 * Mengambil nomor register berikutnya (wajib dipanggil di dalam runWithLock()).
 * Prioritas 1: mendaur ulang nomor batal (status OPEN) di Register_Void_Queue.
 * Prioritas 2: menaikkan counter di Register_Config.
 */


function normalizePeriodCell_(val, regType, tz) {
  const zone = tz || Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rt = String(regType || '').trim().toUpperCase();
  if (val instanceof Date) {
    return rt === 'PPAT' ? Utilities.formatDate(val, zone, 'yyyy') : Utilities.formatDate(val, zone, 'yyyy-MM');
  }
  const s = String(val || '').trim();
  if (rt === 'PPAT' && /^\d{4}-\d{2}/.test(s)) return s.slice(0, 4);
  if (rt === 'NOTARIS' && /^\d{4}-\d{2}/.test(s)) return s.slice(0, 7);
  return s;
}

function resolveRegisterPeriod_(regType, periodStr, tz) {
  const rt = String(regType || 'NOTARIS').trim().toUpperCase();
  const zone = tz || Session.getScriptTimeZone() || 'Asia/Jakarta';
  const raw = String(periodStr || '').trim();
  if (rt === 'PPAT') {
    if (/^\d{4}$/.test(raw)) return raw;
    if (/^\d{4}-\d{2}/.test(raw)) return raw.slice(0, 4);
    return Utilities.formatDate(new Date(), zone, 'yyyy');
  }
  if (rt === 'NOTARIS') {
    if (/^\d{4}-\d{2}$/.test(raw)) return raw;
    return Utilities.formatDate(new Date(), zone, 'yyyy-MM');
  }
  if (rt === 'REPERTORIUM' || rt === 'REPERTORIUM_PPAT' || rt === 'REPERTORIUM_NOTARIS') return 'ALL';
  return 'NONE';
}

function formatRegisterNumber_(regType, regNumber, regPeriod) {
  if (regNumber === '' || regNumber === null || regNumber === undefined) return '';
  const n = Math.max(0, Math.floor(Number(regNumber) || 0));
  if (!n) return '';
  const pad2 = n < 10 ? ('0' + n) : String(n);
  const rt = String(regType || '').trim().toUpperCase();
  if (rt === 'PPAT') {
    const yr = String(regPeriod || '').slice(0, 4) || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy');
    return pad2 + '/' + yr;
  }
  if (rt === 'NOTARIS') return pad2;
  return String(n);
}

function getNextRegisterNumber_(masterSS, regType, aktaType, periodStr) {
  const { sCfg, sVoid } = ensureRegisterSheets_(masterSS);
  const rType = String(regType || 'NOTARIS').trim().toUpperCase();
  // Aturan resmi Deby (Notaris Bu Ponny): 1 buku bersama per kewenangan (akta_type = 'ALL')
  const aType = 'ALL';
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rPeriod = resolveRegisterPeriod_(rType, periodStr, tz);
  const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  // 1) Cek antrean nomor batal (recycle)
  if (sVoid.getLastRow() > 1) {
    const vRows = sVoid.getDataRange().getValues();
    let bestRow = -1;
    let bestNum = Infinity;
    for (let i = 1; i < vRows.length; i++) {
      const rvType = String(vRows[i][1] || '').trim().toUpperCase();
      const rvAkta = String(vRows[i][2] || '').trim().toUpperCase();
      const rvPeriod = normalizePeriodCell_(vRows[i][3], rvType, tz);
      const rvNum = Number(vRows[i][4] || 0);
      const rvStatus = String(vRows[i][6] || '').trim().toUpperCase();
      if (rvStatus === 'OPEN' && rvType === rType && rvPeriod === rPeriod && rvNum > 0) {
        if (rvNum < bestNum) {
          bestNum = rvNum;
          bestRow = i + 1;
        }
      }
    }
    if (bestRow > 0) {
      sVoid.getRange(bestRow, 7).setValue('REUSED');
      return { number: bestNum, regType: rType, aktaType: aType, period: rPeriod, recycled: true };
    }
  }

  // 2) Naikkan counter di Register_Config
  let cfgRow = -1;
  let lastNum = 0;
  if (sCfg.getLastRow() > 1) {
    const cRows = sCfg.getDataRange().getValues();
    for (let i = 1; i < cRows.length; i++) {
      const cType = String(cRows[i][0] || '').trim().toUpperCase();
      const cAkta = String(cRows[i][1] || '').trim().toUpperCase();
      const cPeriod = normalizePeriodCell_(cRows[i][2], cType, tz);
      if (cType === rType && cAkta === aType && cPeriod === rPeriod) {
        cfgRow = i + 1;
        lastNum = Number(cRows[i][3] || 0);
        break;
      }
    }
  }
  const nextNum = Math.max(0, lastNum) + 1;
  if (cfgRow > 0) {
    sCfg.getRange(cfgRow, 4, 1, 2).setValues([[nextNum, nowStr]]);
  } else {
    sCfg.appendRow([rType, aType, "'" + rPeriod, nextNum, nowStr]);
  }
  return { number: nextNum, regType: rType, aktaType: aType, period: rPeriod, recycled: false };
}

/**
 * Mengembalikan daftar nomor register dari order yang dihapus permanen ke Register_Void_Queue.
 */
function recycleOrderRegisterNumbers_(masterSS, entries, deletedOrderId) {
  if (!entries || !entries.length) return 0;
  const { sVoid } = ensureRegisterSheets_(masterSS);
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const nowStr = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm');
  const existing = sVoid.getLastRow() > 1 ? sVoid.getDataRange().getValues() : [];
  const rowsToAdd = [];

  entries.forEach(function(it, idx) {
    const num = Number(it.regNumber || 0);
    if (num <= 0) return;
    const rType = String(it.regType || 'NOTARIS').trim().toUpperCase();
    if (rType === 'PERIZINAN') return;
    const aType = 'ALL'; // Aturan resmi 4 buku paten bersama
    const rPeriod = normalizePeriodCell_(it.regPeriod, rType, tz);
    const safePer = /^\d{4}-\d{2}$/.test(rPeriod) ? ("'" + rPeriod) : rPeriod;

    // Cegah duplikasi entri OPEN yang sama
    let dup = false;
    for (let i = 1; i < existing.length; i++) {
      if (String(existing[i][6] || '').trim().toUpperCase() === 'OPEN' &&
          String(existing[i][1] || '').trim().toUpperCase() === rType &&
          String(existing[i][2] || '').trim().toUpperCase() === aType &&
          normalizePeriodCell_(existing[i][3], rType, tz) === rPeriod &&
          Number(existing[i][4] || 0) === num) {
        dup = true;
        break;
      }
    }
    if (!dup) {
      rowsToAdd.push([
        'VOID-' + Date.now() + '-' + idx,
        rType, aType, safePer, num,
        String(deletedOrderId || ''), 'OPEN', nowStr
      ]);
    }
  });

  if (rowsToAdd.length > 0) {
    const startR = sVoid.getLastRow() + 1;
    sVoid.getRange(startR, 1, rowsToAdd.length, 8).setValues(rowsToAdd);
    sVoid.getRange(startR, 4, rowsToAdd.length, 1).setNumberFormat('@');
  }
  return rowsToAdd.length;
}

function peekNextRegisterNumber_(masterSS, regType, aktaType, periodStr, simState) {
  const rType = String(regType || 'NOTARIS').trim().toUpperCase();
  if (rType === 'PERIZINAN') {
    return { number: null, regType: rType, aktaType: String(aktaType || 'UMUM').trim().toUpperCase(), period: 'NONE', recycled: false, skip: true };
  }
  const aType = 'ALL';
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rPeriod = resolveRegisterPeriod_(rType, periodStr, tz);
  const key = rType + '||' + aType + '||' + rPeriod;

  if (!simState[key]) {
    const voidNums = [];
    const sVoid = masterSS.getSheetByName('Register_Void_Queue');
    if (sVoid && sVoid.getLastRow() > 1) {
      const vRows = sVoid.getDataRange().getValues();
      for (let i = 1; i < vRows.length; i++) {
        if (String(vRows[i][6] || '').trim().toUpperCase() === 'OPEN' &&
            String(vRows[i][1] || '').trim().toUpperCase() === rType &&
            normalizePeriodCell_(vRows[i][3], String(vRows[i][1] || '').trim().toUpperCase(), tz) === rPeriod) {
          const vn = Number(vRows[i][4] || 0);
          if (vn > 0) voidNums.push(vn);
        }
      }
      voidNums.sort((a, b) => a - b);
    }
    let lastNum = 0;
    const sCfg = masterSS.getSheetByName('Register_Config');
    if (sCfg && sCfg.getLastRow() > 1) {
      const cRows = sCfg.getDataRange().getValues();
      for (let i = 1; i < cRows.length; i++) {
        if (String(cRows[i][0] || '').trim().toUpperCase() === rType &&
            String(cRows[i][1] || '').trim().toUpperCase() === aType &&
            normalizePeriodCell_(cRows[i][2], String(cRows[i][0] || '').trim().toUpperCase(), tz) === rPeriod) {
          lastNum = Number(cRows[i][3] || 0);
          break;
        }
      }
    }
    simState[key] = { voidNums: voidNums, nextNum: Math.max(0, lastNum) + 1 };
  }

  const st = simState[key];
  if (st.voidNums.length > 0) {
    return { number: st.voidNums.shift(), regType: rType, aktaType: aType, period: rPeriod, recycled: true, skip: false };
  }
  const num = st.nextNum;
  st.nextNum++;
  return { number: num, regType: rType, aktaType: aType, period: rPeriod, recycled: false, skip: false };
}

/**
 * RPC untuk menampilkan estimasi nomor akta/register di Modal Preview Menu 1.
 */
function previewNextRegisterNumbersGAS(token, scopeItems) {
  const session = getSessionFromToken(token);
  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const simState = {};
  const list = Array.isArray(scopeItems) ? scopeItems : [];
  const results = list.map(function(sc, idx) {
    const rType = String((sc && sc.regType) || 'NOTARIS').trim().toUpperCase();
    const rPer = resolveRegisterPeriod_(rType, '', tz);
    const est = peekNextRegisterNumber_(masterSS, rType, 'ALL', rPer, simState);
    let repNum = null;
    if (rType !== 'PERIZINAN') {
      const repTypeKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
      const repEst = peekNextRegisterNumber_(masterSS, repTypeKey, 'ALL', 'ALL', simState);
      repNum = repEst.number;
    }
    return {
      index: idx,
      regType: est.regType,
      aktaType: String((sc && (sc.aktaType || sc.name)) || 'UMUM').trim().toUpperCase(),
      period: est.period,
      number: est.number,
      display: est.skip ? '' : formatRegisterNumber_(est.regType, est.number, est.period),
      repertoriumNo: repNum,
      recycled: est.recycled,
      skip: est.skip
    };
  });
  return { success: true, estimates: results };
}
