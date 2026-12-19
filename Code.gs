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
