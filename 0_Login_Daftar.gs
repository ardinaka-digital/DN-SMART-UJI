// =====================================================================
// FILE: 0_Login_Daftar.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE: 0_Login_Daftar.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE 2 (TAHAP 1 - UPGRADE A+) : 0_Login_Daftar.gs
// FUNGSI                        : Setup Drive, DB_GLOBAL_AUTH (22 Kolom),
//                                 Daftar Notaris + Alamat/Email/WA(0)/Logo,
//                                 Email HTML Nuansa Notaris, & Login RBAC
// =====================================================================

function getDefaultOwnerPermissions() {
  return {
    isOwner: true,
    rolePreset: 'Owner',
    isPicProgress: true,
    menus: { menu1: true, menu2: true, menu3: true, menu4: true, menu5: true, menu6: true },
    actions: {
      canView: true,
      canEdit: true,
      canFinalizePending: true,
      canUploadFile: true,
      canDownloadFile: true,
      canManageBox: true,
      canDeletePermanent: true,
      canPrintPdf: true
    }
  };
}

function getDefaultStaffPermissions() {
  return {
    isOwner: false,
    rolePreset: 'Custom',
    isPicProgress: false,
    menus: { menu1: true, menu2: true, menu3: true, menu4: false, menu5: false, menu6: false },
    actions: {
      canView: true,
      canEdit: true,
      canFinalizePending: true,
      canUploadFile: true,
      canDownloadFile: true,
      canManageBox: true,
      canDeletePermanent: false,
      canPrintPdf: true
    }
  };
}

function normalizePermissions(rawPerms, isOwner) {
  if (isOwner) return getDefaultOwnerPermissions();
  const base = getDefaultStaffPermissions();
  const p = rawPerms && typeof rawPerms === 'object' ? rawPerms : {};
  const m = p.menus || {};
  const a = p.actions || {};
  const canView = a.canView !== undefined ? Boolean(a.canView) : base.actions.canView;
  const canEdit = a.canEdit !== undefined ? Boolean(a.canEdit) : base.actions.canEdit;
  const isPicProg = Boolean(p.isPicProgress);
  return {
    isOwner: false,
    rolePreset: String(p.rolePreset || 'Custom'),
    isPicProgress: isPicProg,
    menus: {
      menu1: m.menu1 !== undefined ? Boolean(m.menu1) : base.menus.menu1,
      menu2: m.menu2 !== undefined ? Boolean(m.menu2) : base.menus.menu2,
      menu3: m.menu3 !== undefined ? Boolean(m.menu3) : base.menus.menu3,
      menu4: false,
      menu5: m.menu5 !== undefined ? Boolean(m.menu5) : isPicProg,
      menu6: m.menu6 !== undefined ? Boolean(m.menu6) : false
    },
    actions: {
      canView: canView,
      canEdit: canEdit,
      canFinalizePending: a.canFinalizePending !== undefined ? Boolean(a.canFinalizePending) : canEdit,
      canUploadFile: a.canUploadFile !== undefined ? Boolean(a.canUploadFile) : canEdit,
      canDownloadFile: a.canDownloadFile !== undefined ? Boolean(a.canDownloadFile) : canView,
      canManageBox: a.canManageBox !== undefined ? Boolean(a.canManageBox) : canEdit,
      canDeletePermanent: a.canDeletePermanent !== undefined ? Boolean(a.canDeletePermanent) : false,
      canPrintPdf: a.canPrintPdf !== undefined ? Boolean(a.canPrintPdf) : canView
    }
  };
}

/**
 * Memastikan DB_GLOBAL_AUTH -> Users_Notaris memiliki 22 kolom lengkap
 */
/**
 * Memastikan sheet Staff_Users tersedia di DB_MASTER masing-masing kantor (100% terpisah dari DB_GLOBAL_AUTH)
 */
function ensureStaffUsersSheet(masterSS) {
  let sStaff = masterSS.getSheetByName('Staff_Users');
  const headers = [
    'staff_id', 'nama', 'username', 'password_hash', 'role',
    'status', 'email', 'no_wa', 'created_at', 'permissions_json'
  ];
  if (!sStaff) {
    sStaff = masterSS.insertSheet('Staff_Users');
    sStaff.getRange(1, 1, 1, headers.length).setValues([headers]);
    sStaff.setFrozenRows(1);
    sStaff.getRange('H:H').setNumberFormat('@');
    return sStaff;
  }
  if (sStaff.getLastRow() === 0) {
    sStaff.getRange(1, 1, 1, headers.length).setValues([headers]);
    sStaff.setFrozenRows(1);
  }
  sStaff.getRange('H:H').setNumberFormat('@');
  return sStaff;
}

/**
 * Memastikan sheet indeks tipis Staff_Routing tersedia di DB_GLOBAL_AUTH
 * (Hanya menyimpan username -> notaris_id -> db_master_id -> staff_id untuk login otomatis cepat tanpa input kode kantor)
 */
function ensureStaffRoutingSheet(authSS) {
  let sRoute = authSS.getSheetByName('Staff_Routing');
  const headers = ['username', 'notaris_id', 'db_master_id', 'staff_id'];
  if (!sRoute) {
    sRoute = authSS.insertSheet('Staff_Routing');
    sRoute.getRange(1, 1, 1, headers.length).setValues([headers]);
    sRoute.setFrozenRows(1);
    return sRoute;
  }
  if (sRoute.getLastRow() === 0) {
    sRoute.getRange(1, 1, 1, headers.length).setValues([headers]);
    sRoute.setFrozenRows(1);
  }
  return sRoute;
}

function upsertStaffRouting(authSS, username, notarisId, dbMasterId, staffId) {
  const sRoute = ensureStaffRoutingSheet(authSS);
  const rows = sRoute.getDataRange().getValues();
  const uname = String(username || '').trim().toLowerCase();
  const sId = String(staffId || '');
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][3]) === sId || String(rows[i][0]).trim().toLowerCase() === uname) {
      sRoute.getRange(i + 1, 1, 1, 4).setValues([[uname, String(notarisId), String(dbMasterId), sId]]);
      return;
    }
  }
  sRoute.appendRow([uname, String(notarisId), String(dbMasterId), sId]);
}

function removeStaffRoutingByStaffId(authSS, staffId) {
  const sRoute = authSS.getSheetByName('Staff_Routing');
  if (!sRoute || sRoute.getLastRow() <= 1) return;
  const rows = sRoute.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][3]) === String(staffId)) {
      sRoute.deleteRow(i + 1);
    }
  }
}

function removeStaffRoutingByNotarisId(authSS, notarisId) {
  const sRoute = authSS.getSheetByName('Staff_Routing');
  if (!sRoute || sRoute.getLastRow() <= 1) return;
  const rows = sRoute.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1]) === String(notarisId)) {
      sRoute.deleteRow(i + 1);
    }
  }
}

/**
 * Konfigurasi Global Kontrol Masa Aktif, Pembayaran (QRIS & Rekening), & Notifikasi Kuota/Jatuh Tempo
 */
function getMaintenanceConfigObj() {
  const defCfg = {
    devEmail: getScriptProp('DN_SMART_DEV_EMAIL') || 'ardinaka.digital@gmail.com',
    devWa: '',
    qrisFileId: '',
    bankAccounts: [
      { bank: 'Bank Mandiri', rek: '-', atasNama: 'Ardinaka Digital' }
    ],
    packages: [
      { label: '1 Bulan', months: 1, price: 250000 },
      { label: '3 Bulan', months: 3, price: 700000 },
      { label: '1 Tahun', months: 12, price: 2500000 }
    ],
    warnDaysBefore: 10,
    warnIntervalDays: 1,
    quotaWarnRemainingPct: 10
  };
  const raw = getScriptProp('DN_SMART_MAINT_CONFIG');
  if (!raw) return defCfg;
  try {
    const parsed = JSON.parse(raw);
    return {
      devEmail: String(parsed.devEmail || defCfg.devEmail),
      devWa: String(parsed.devWa || ''),
      qrisFileId: String(parsed.qrisFileId || ''),
      bankAccounts: Array.isArray(parsed.bankAccounts) && parsed.bankAccounts.length ? parsed.bankAccounts : defCfg.bankAccounts,
      packages: Array.isArray(parsed.packages) && parsed.packages.length ? parsed.packages : defCfg.packages,
      warnDaysBefore: parsed.warnDaysBefore !== undefined ? Number(parsed.warnDaysBefore) : 10,
      warnIntervalDays: parsed.warnIntervalDays !== undefined ? Number(parsed.warnIntervalDays) : 1,
      quotaWarnRemainingPct: parsed.quotaWarnRemainingPct !== undefined ? Number(parsed.quotaWarnRemainingPct) : 10
    };
  } catch (e) {
    return defCfg;
  }
}

function getMaintenancePublicConfigGAS() {
  const cfg = getMaintenanceConfigObj();
  return {
    devEmail: cfg.devEmail,
    devWa: cfg.devWa,
    qrisDataUrl: cfg.qrisFileId ? getLogoDataUrlById(cfg.qrisFileId) : '',
    bankAccounts: cfg.bankAccounts,
    packages: cfg.packages,
    warnDaysBefore: cfg.warnDaysBefore,
    warnIntervalDays: cfg.warnIntervalDays,
    quotaWarnRemainingPct: cfg.quotaWarnRemainingPct
  };
}

function ensureMaintenanceSheetsGAS_(authSS) {
  let sReq = authSS.getSheetByName('Maintenance_Requests');
  if (!sReq) {
    sReq = authSS.insertSheet('Maintenance_Requests');
    sReq.getRange(1, 1, 1, 15).setValues([[
      'req_id', 'notaris_id', 'nama_kantor', 'requester', 'paket_label',
      'months', 'nominal', 'bank_tujuan', 'catatan', 'bukti_file_id',
      'bukti_url', 'status', 'created_at', 'processed_at', 'dev_note'
    ]]);
    sReq.setFrozenRows(1);
  }
  let sAck = authSS.getSheetByName('Notification_Ack_Logs');
  if (!sAck) {
    sAck = authSS.insertSheet('Notification_Ack_Logs');
    sAck.getRange(1, 1, 1, 9).setValues([[
      'ack_id', 'notaris_id', 'nama_kantor', 'username', 'nama_user',
      'role', 'notif_type', 'detail', 'acked_at'
    ]]);
    sAck.setFrozenRows(1);
  }
  let sEmail = authSS.getSheetByName('Email_Send_Logs');
  if (!sEmail) {
    sEmail = authSS.insertSheet('Email_Send_Logs');
    sEmail.getRange(1, 1, 1, 10).setValues([[
      'log_id', 'sent_at', 'to_email', 'subject', 'badge_type',
      'status', 'error_msg', 'attachment_name', 'attachment_file_id', 'attachment_url'
    ]]);
    sEmail.setFrozenRows(1);
  }
  return { sReq: sReq, sAck: sAck, sEmail: sEmail };
}

function logEmailSendGAS_(toEmail, subject, badgeType, status, errorMsg, attachmentMeta) {
  try {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    if (!authDbId) return;
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const meta = attachmentMeta || {};
    sheets.sEmail.appendRow([
      'EML-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
      nowStr,
      String(toEmail || ''),
      String(subject || ''),
      String(badgeType || 'SYSTEM'),
      String(status || 'TERKIRIM'),
      String(errorMsg || ''),
      String(meta.name || ''),
      String(meta.fileId || ''),
      String(meta.url || '')
    ]);
  } catch (e) {}
}


function getLatestMaintStatusForNotaris(notarisId, username) {
  try {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    if (!authDbId || !notarisId) return null;
    const authSS = SpreadsheetApp.openById(authDbId);
    const sReq = authSS.getSheetByName('Maintenance_Requests');
    if (!sReq) return null;
    const rows = sReq.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][1] || '') === String(notarisId)) {
        const reqId = String(rows[i][0] || '');
        const status = String(rows[i][11] || '');
        let isAcked = false;
        const isApproved = (status === 'APPROVED' || status === 'DISETUJUI');
        if (isApproved && username) {
          const sAck = authSS.getSheetByName('Notification_Ack_Logs');
          if (sAck) {
            const targetKey = 'STATUS_REQ_' + reqId + '_' + status;
            const targetUser = String(username || '').toLowerCase();
            const ackRows = sAck.getDataRange().getValues();
            for (let j = ackRows.length - 1; j >= 1; j--) {
              if (String(ackRows[j][1] || '') === String(notarisId) &&
                  String(ackRows[j][3] || '').toLowerCase() === targetUser &&
                  String(ackRows[j][6] || '') === targetKey) {
                isAcked = true;
                break;
              }
            }
          }
        }
        return {
          reqId: reqId,
          paketLabel: String(rows[i][4] || ''),
          nominal: Number(rows[i][6] || 0),
          status: status,
          createdAt: String(rows[i][12] || ''),
          processedAt: String(rows[i][13] || ''),
          devNote: String(rows[i][14] || ''),
          isAcked: isAcked
        };
      }
    }
  } catch (e) {}
  return null;
}

function calcSisaHariFromDateStr(expStr) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(expStr || ''))) return 999;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const expDate = new Date(String(expStr) + 'T00:00:00');
  const calc = Math.ceil((expDate - today) / (1000 * 60 * 60 * 24));
  return isNaN(calc) ? 999 : calc;
}

function ensureAuthSchemaCols(sheet) {
  const headers = [
    'notaris_id', 'nama_notaris', 'username', 'password_hash', 'role',
    'parent_notaris_id', 'root_folder_id', 'db_master_id', 'db_detail_id',
    'db_logs_id', 'berkas_folder_id', 'pending_folder_id', 'status',
    'expired_at', 'quota_limit_mb', 'created_at',
    'nama_notaris_ppat', 'logo_file_id', 'permissions_json',
    'alamat_kantor', 'email_notaris', 'no_wa', 'max_staff_limit'
  ];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange('V:V').setNumberFormat('@');
    return;
  }
  const lastCol = sheet.getLastColumn();
  if (lastCol < headers.length) {
    for (let c = lastCol + 1; c <= headers.length; c++) {
      sheet.getRange(1, c).setValue(headers[c - 1]);
    }
  }
  sheet.getRange('V:V').setNumberFormat('@');
}

/**
 * Mengambil Data URL Base64 dari file Logo di Google Drive (ringan untuk jsPDF)
 */
function getLogoDataUrlById(fileId) {
  if (!fileId) return '';
  const cacheKey = 'DN_LOGO_' + String(fileId);
  try {
    const cached = CacheService.getScriptCache().get(cacheKey);
    if (cached) return cached;
    const file = DriveApp.getFileById(String(fileId));
    const blob = file.getBlob();
    const bytes = blob.getBytes();
    if (bytes.length > 10 * 1024 * 1024) return '';
    const mime = blob.getContentType() || 'image/png';
    const dataUrl = 'data:' + mime + ';base64,' + Utilities.base64Encode(bytes);
    if (dataUrl.length < 95000) {
      CacheService.getScriptCache().put(cacheKey, dataUrl, 21600);
    }
    return dataUrl;
  } catch (e) {
    return '';
  }
}

/**
 * Template Email HTML Profesional Nuansa Notaris & PPAT (Navy & Gold)
 */
function sendNotarisNotificationEmail(toEmail, subject, badgeText, title, introText, detailRows, footerNote, attachments, attachmentMeta) {
  const cleanEmail = String(toEmail || '').trim();
  const meta = attachmentMeta || (attachments && attachments.length ? { name: attachments[0].getName() } : null);
  if (!cleanEmail || cleanEmail.indexOf('@') === -1) {
    logEmailSendGAS_(cleanEmail || '(Email Kosong)', subject, badgeText, 'NO_EMAIL', 'Alamat email belum diisi / tidak valid', meta);
    return false;
  }

  const rowsHtml = (detailRows || []).map(item => `
    <tr>
      <td style="padding:10px 14px;border-bottom:1px solid #e2e8f0;color:#475569;font-size:13px;font-weight:600;width:38%;background:#f8fafc;">${item.label}</td>
      <td style="padding:10px 14px;border-bottom:1px solid #e2e8f0;color:#0f172a;font-size:13px;font-weight:700;">${item.value}</td>
    </tr>
  `).join('');

  const htmlBody = `
  <div style="font-family:'Segoe UI',Arial,sans-serif;background:#f1f5f9;padding:28px 16px;margin:0;">
    <div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #cbd5e1;box-shadow:0 10px 25px rgba(15,23,42,0.08);">
      <div style="background:linear-gradient(135deg,#0f172a 0%,#1e3a8a 100%);padding:26px 28px;border-bottom:4px solid #d97706;">
        <div style="display:inline-block;padding:4px 10px;border-radius:999px;background:rgba(251,191,36,0.18);border:1px solid rgba(251,191,36,0.45);color:#fcd34d;font-size:11px;font-weight:800;letter-spacing:1px;text-transform:uppercase;">
          ${badgeText || 'DN SMART • DIGITAL NOTARIS'}
        </div>
        <h1 style="margin:12px 0 4px;color:#ffffff;font-size:21px;font-weight:800;letter-spacing:-0.3px;">${title}</h1>
        <p style="margin:0;color:#cbd5e1;font-size:12px;">Sistem Manajemen Kantor Notaris &amp; PPAT Terintegrasi Cloud</p>
      </div>
      <div style="padding:26px 28px;color:#334155;font-size:14px;line-height:1.6;">
        <p style="margin:0 0 18px;">${introText}</p>
        <table style="width:100%;border-collapse:collapse;border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;margin-bottom:20px;">
          ${rowsHtml}
        </table>
        <div style="background:#fffbeb;border-left:4px solid #d97706;padding:12px 14px;border-radius:6px;font-size:12px;color:#78350f;">
          ${footerNote || 'Harap simpan informasi ini dengan aman. Jika Anda tidak merasa melakukan aktivitas ini, segera hubungi Administrator / Developer DN Smart.'}
        </div>
      </div>
      <div style="background:#0f172a;padding:18px 28px;text-align:center;color:#94a3b8;font-size:11px;line-height:1.6;">
        Email resmi otomatis dari <strong style="color:#fcd34d;">DN Smart — Digital Notaris Smart</strong>.<br/>
        Dikirim pada ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm')} WIB<br/>
        <span style="color:#cbd5e1;font-weight:700;">Developed by Ardinaka.Digital</span>
      </div>
    </div>
  </div>`;

  try {
    const mailOpts = {
      to: cleanEmail,
      subject: subject,
      htmlBody: htmlBody,
      name: 'DN Smart — Digital Notaris'
    };
    if (attachments && attachments.length) {
      mailOpts.attachments = attachments;
    }
    MailApp.sendEmail(mailOpts);
    logEmailSendGAS_(cleanEmail, subject, badgeText, 'TERKIRIM', '', meta);
    return true;
  } catch (e) {
    Logger.log('Gagal kirim email ke ' + cleanEmail + ': ' + e.message);
    logEmailSendGAS_(cleanEmail, subject, badgeText, 'GAGAL', e.message, meta);
    return false;
  }
}

/**
 * JALANKAN SEKALI SAJA dari editor Apps Script.
 */
function initRootDNSmart() {
  const existingRootId = getScriptProp('DN_SMART_ROOT_ID');
  const existingAuthId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (existingRootId && existingAuthId) {
    const authSS = SpreadsheetApp.openById(existingAuthId);
    ensureAuthSchemaCols(authSS.getSheetByName('Users_Notaris'));
    return { status: 'ALREADY_EXISTS', rootId: existingRootId, authDbId: existingAuthId };
  }

  const rootFolder = DriveApp.createFolder('DN - SMART');
  const authSS = SpreadsheetApp.create('DB_GLOBAL_AUTH');
  DriveApp.getFileById(authSS.getId()).moveTo(rootFolder);

  const userSheet = authSS.getSheets()[0];
  userSheet.setName('Users_Notaris');
  ensureAuthSchemaCols(userSheet);

  setScriptProp('DN_SMART_ROOT_ID', rootFolder.getId());
  setScriptProp('DN_SMART_AUTH_DB_ID', authSS.getId());
  if (!getScriptProp('DN_SMART_DEV_USER')) {
    setScriptProp('DN_SMART_DEV_USER', 'dev.dnsmart');
  }
  if (!getScriptProp('DN_SMART_DEV_PASS_HASH')) {
    setScriptProp('DN_SMART_DEV_PASS_HASH', hashPassword('devsmart2026'));
  }

  Logger.log('Inisialisasi DN - SMART sukses! Root ID: ' + rootFolder.getId());
  return { status: 'CREATED', rootId: rootFolder.getId(), authDbId: authSS.getId() };
}

/**
 * Daftar Akun Notaris Baru -> Drive + 3 DB + Alamat + Email + WA (0 tetap terjaga) + Kirim Email Selamat Datang
 */
function registerNotaris(payload) {
  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const rootId = getScriptProp('DN_SMART_ROOT_ID');
    if (!authDbId || !rootId) throw new Error('Sistem belum diinisialisasi. Jalankan initRootDNSmart() dulu.');

    const namaNotaris = String(payload.namaNotaris || '').trim();
    const namaNotarisPpat = String(payload.namaNotarisPpat || namaNotaris).trim();
    const alamatKantor = String(payload.alamatKantor || '').trim();
    const emailNotaris = String(payload.emailNotaris || '').trim().toLowerCase();
    const noWa = String(payload.noWa || '').replace(/[^\d+]/g, '');
    const username = String(payload.username || '').trim().toLowerCase();
    const password = String(payload.password || '');

    if (!namaNotaris || !username || password.length < 6) {
      throw new Error('Nama Kantor/Notaris, username, dan kata sandi (min 6 karakter) wajib diisi.');
    }
    if (!payload.skipContactValidation && (!alamatKantor || !emailNotaris || !noWa)) {
      throw new Error('Alamat kantor, email, dan nomor WhatsApp wajib diisi.');
    }

    const authSS = SpreadsheetApp.openById(authDbId);
    const sheet = authSS.getSheetByName('Users_Notaris');
    ensureAuthSchemaCols(sheet);

    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][2]).trim().toLowerCase() === username) {
        throw new Error('Username "' + username + '" sudah terdaftar.');
      }
    }
    const sRouteReg = ensureStaffRoutingSheet(authSS);
    const rRowsReg = sRouteReg.getDataRange().getValues();
    for (let i = 1; i < rRowsReg.length; i++) {
      if (String(rRowsReg[i][0]).trim().toLowerCase() === username) {
        throw new Error('Username "' + username + '" sudah dipakai oleh akun staf.');
      }
    }

    const notarisId = 'NTR-' + Math.floor(1000 + Math.random() * 9000);
    const rootFolder = DriveApp.getFolderById(rootId);
    const safeName = namaNotaris.replace(/[\\/:*?"<>|]/g, '_');
    const notarisFolder = rootFolder.createFolder(notarisId + ' - ' + safeName);

    const dbFolder = notarisFolder.createFolder('00_DATABASE');
    const berkasFolder = notarisFolder.createFolder('01_BERKAS_KONSUMEN');
    const pendingFolder = notarisFolder.createFolder('02_DRAFT_PENDING');

    let logoFileId = '';
    if (payload.logoData && payload.logoData.base64) {
      const decoded = Utilities.base64Decode(payload.logoData.base64);
      const mime = payload.logoData.mimeType || 'image/png';
      const ext = mime.indexOf('jpeg') > -1 || mime.indexOf('jpg') > -1 ? 'jpg' : 'png';
      const blob = Utilities.newBlob(decoded, mime, 'LOGO_' + notarisId + '.' + ext);
      logoFileId = dbFolder.createFile(blob).getId();
    }

    const masterSS = SpreadsheetApp.create('DB_MASTER_' + notarisId);
    const detailSS = SpreadsheetApp.create('DB_DETAIL_' + notarisId);
    const logsSS = SpreadsheetApp.create('DB_LOGS_' + notarisId);

    DriveApp.getFileById(masterSS.getId()).moveTo(dbFolder);
    DriveApp.getFileById(detailSS.getId()).moveTo(dbFolder);
    DriveApp.getFileById(logsSS.getId()).moveTo(dbFolder);

    if (typeof setupSheetMenu1 === 'function') setupSheetMenu1(masterSS, detailSS);
    if (typeof setupSheetMenu2 === 'function') setupSheetMenu2(detailSS, logsSS);
    if (typeof setupSheetMenu3 === 'function') setupSheetMenu3(detailSS);
    ensureStaffUsersSheet(masterSS);

    const expDate = new Date();
    expDate.setDate(expDate.getDate() + 30);
    const expStr = Utilities.formatDate(expDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

    const newRowIdx = sheet.getLastRow() + 1;
    // Pastikan kolom no_wa berformat Teks (@) agar angka 0 di depan tidak hilang
    sheet.getRange(newRowIdx, 22).setNumberFormat('@');
    sheet.getRange(newRowIdx, 1, 1, 22).setValues([[
      notarisId, namaNotaris, username, hashPassword(password), 'Notaris / Kepala Kantor',
      notarisId, notarisFolder.getId(), masterSS.getId(), detailSS.getId(),
      logsSS.getId(), berkasFolder.getId(), pendingFolder.getId(), 'AKTIF',
      expStr, 1024, nowStr,
      namaNotarisPpat, logoFileId, JSON.stringify(getDefaultOwnerPermissions()),
      alamatKantor, emailNotaris, String(noWa)
    ]]);

    // Kirim Email Otomatis Ucapan Terima Kasih + Username & Password
    let emailSent = false;
    if (emailNotaris && !payload.skipEmail) {
      emailSent = sendNotarisNotificationEmail(
        emailNotaris,
        'Selamat Datang di DN Smart — Akun Kantor Notaris Anda Aktif (' + notarisId + ')',
        'PENDAFTARAN KANTOR BERHASIL',
        'Terima Kasih Telah Bergabung di DN Smart',
        'Yth. <strong>' + namaNotarisPpat + '</strong>,<br/>Terima kasih telah mendaftarkan kantor Anda pada aplikasi <strong>DN Smart (Digital Notaris Smart)</strong>. Workspace Google Drive, database terpisah, dan panel manajemen akta Anda telah berhasil disiapkan. Berikut adalah detail akses akun Anda:',
        [
          { label: 'ID Kantor Notaris', value: notarisId },
          { label: 'Nama Kantor', value: namaNotaris },
          { label: 'Nama Notaris & PPAT', value: namaNotarisPpat },
          { label: 'Alamat Kantor', value: alamatKantor || '-' },
          { label: 'No. WhatsApp', value: noWa || '-' },
          { label: 'Username Login', value: username },
          { label: 'Kata Sandi', value: password },
          { label: 'Masa Aktif & Kuota', value: 'Aktif s/d ' + expStr + ' (Kuota 1 GB)' }
        ],
        'Demi keamanan kantor Anda, segera ubah kata sandi secara berkala atau atur akun staf Anda melalui menu <strong>Pengaturan &amp; Staf</strong> setelah login.'
      );
    }

    return {
      success: true,
      notarisId: notarisId,
      expiredAt: expStr,
      quotaLimitMb: 1024,
      emailSent: emailSent,
      message: 'Pendaftaran sukses! ' + (emailSent ? 'Detail akun & kata sandi telah dikirim ke ' + emailNotaris + '.' : 'Silakan login menggunakan username Anda.')
    };
  });
}

/**
 * Login otomatis & cepat untuk Developer, Owner Notaris, maupun Staf/Karyawan
 * (Staf cukup isi Username & Sandi, langsung diarahkan ke DB_MASTER kantornya via Staff_Routing)
 */
function loginUser(payload) {
  const username = String(payload.username || '').trim().toLowerCase();
  const password = String(payload.password || '');
  const passHash = hashPassword(password);

  const devUser = (getScriptProp('DN_SMART_DEV_USER') || '').toLowerCase();
  const devHash = getScriptProp('DN_SMART_DEV_PASS_HASH') || '';
  if (devUser && username === devUser && passHash === devHash) {
    const token = Utilities.getUuid();
    const sessionObj = {
      token: token,
      role: 'Developer',
      namaNotaris: 'Developer System',
      username: username,
      notarisId: 'DEV-ROOT'
    };
    CacheService.getScriptCache().put('SESI_' + token, JSON.stringify(sessionObj), 21600);
    return { success: true, session: sessionObj, logoDataUrl: '' };
  }

  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (!authDbId) throw new Error('Database Auth belum diinisialisasi. Jalankan initRootDNSmart() dulu.');

  const authSS = SpreadsheetApp.openById(authDbId);
  const sheet = authSS.getSheetByName('Users_Notaris');
  if (sheet.getLastColumn() < 22) ensureAuthSchemaCols(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) throw new Error('Username atau kata sandi salah.');
  const rows = sheet.getRange(1, 1, lastRow, Math.max(22, sheet.getLastColumn())).getValues();
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  // 1. Cek Owner Notaris (atau akun staf lama sebelum termigrasi) di Users_Notaris
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[2]).trim().toLowerCase() === username && String(r[3]) === passHash) {
      if (String(r[12]) !== 'AKTIF') {
        throw new Error('Akun Anda sedang dinonaktifkan.');
      }
      const expiredAt = (r[13] instanceof Date)
        ? Utilities.formatDate(r[13], tz, 'yyyy-MM-dd')
        : String(r[13] || '').slice(0, 10);
      const sisaHari = calcSisaHariFromDateStr(expiredAt);
      const isExpired = Boolean(expiredAt && expiredAt < todayStr);

      const isOwner = String(r[0]) === String(r[5]);
      let parentInfo = {};
      if (!isOwner) {
        const pId = String(r[5]);
        for (let j = 1; j < rows.length; j++) {
          if (String(rows[j][0]) === pId) {
            parentInfo = {
              namaNotarisPpat: String(rows[j][16] || rows[j][1] || ''),
              logoFileId: String(rows[j][17] || ''),
              alamatKantor: String(rows[j][19] || ''),
              emailNotaris: String(rows[j][20] || ''),
              noWa: String(rows[j][21] || '')
            };
            break;
          }
        }
      }
      const namaNotarisPpat = String(r[16] || parentInfo.namaNotarisPpat || r[1] || '');
      const logoFileId = String(r[17] || parentInfo.logoFileId || '');
      const alamatKantor = String(r[19] || parentInfo.alamatKantor || '');
      const emailNotaris = String(r[20] || parentInfo.emailNotaris || '');
      const noWa = String(r[21] || parentInfo.noWa || '');

      let permissions = getDefaultOwnerPermissions();
      if (!isOwner) {
        let parsed = null;
        if (r[18]) { try { parsed = JSON.parse(String(r[18])); } catch (e) {} }
        permissions = normalizePermissions(parsed, false);
      }

      const token = Utilities.getUuid();
      const sessionObj = {
        token: token,
        notarisId: String(r[0]),
        namaNotaris: String(r[1]),
        namaNotarisPpat: namaNotarisPpat,
        alamatKantor: alamatKantor,
        emailNotaris: emailNotaris,
        noWa: noWa,
        username: String(r[2]),
        role: String(r[4]),
        isOwner: isOwner,
        parentNotarisId: String(r[5]),
        rootFolderId: String(r[6]),
        dbMasterId: String(r[7]),
        dbDetailId: String(r[8]),
        dbLogsId: String(r[9]),
        berkasFolderId: String(r[10]),
        pendingFolderId: String(r[11]),
        expiredAt: expiredAt,
        sisaHari: sisaHari,
        isExpired: isExpired,
        quotaLimitMb: Number(r[14]) || 1024,
        logoFileId: logoFileId,
        permissions: permissions
      };

      CacheService.getScriptCache().put('SESI_' + token, JSON.stringify(sessionObj), 21600);
      return { success: true, session: sessionObj, logoDataUrl: getLogoDataUrlById(logoFileId), maintenanceConfig: getMaintenancePublicConfigGAS(), latestMaintStatus: getLatestMaintStatusForNotaris(sessionObj.parentNotarisId || sessionObj.notarisId, sessionObj.username) };
    }
  }

  // 2. Cek Staf/Karyawan otomatis lewat Staff_Routing -> langsung buka 1 DB_MASTER kantornya
  const sRoute = authSS.getSheetByName('Staff_Routing');
  if (sRoute && sRoute.getLastRow() > 1) {
    const rRows = sRoute.getRange(1, 1, sRoute.getLastRow(), 4).getValues();
    let routeHit = null;
    for (let i = 1; i < rRows.length; i++) {
      if (String(rRows[i][0]).trim().toLowerCase() === username) {
        routeHit = {
          notarisId: String(rRows[i][1]),
          dbMasterId: String(rRows[i][2])
        };
        break;
      }
    }
    if (routeHit && routeHit.notarisId && routeHit.dbMasterId) {
      let ownerRow = null;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === routeHit.notarisId && String(rows[i][0]) === String(rows[i][5])) {
          ownerRow = rows[i];
          break;
        }
      }
      if (!ownerRow) throw new Error('Kantor induk akun staf tidak ditemukan.');
      if (String(ownerRow[12]) !== 'AKTIF') throw new Error('Akun kantor ini sedang dinonaktifkan oleh Developer.');
      const ownerExp = (ownerRow[13] instanceof Date)
        ? Utilities.formatDate(ownerRow[13], tz, 'yyyy-MM-dd')
        : String(ownerRow[13] || '').slice(0, 10);
      const sisaHariStaff = calcSisaHariFromDateStr(ownerExp);
      const isExpiredStaff = Boolean(ownerExp && ownerExp < todayStr);

      const masterSS = SpreadsheetApp.openById(routeHit.dbMasterId);
      const sStaff = ensureStaffUsersSheet(masterSS);
      const sLast = sStaff.getLastRow();
      const sRows = sLast > 1 ? sStaff.getRange(1, 1, sLast, 10).getValues() : [];
      for (let j = 1; j < sRows.length; j++) {
        const sr = sRows[j];
        if (String(sr[2]).trim().toLowerCase() === username && String(sr[3]) === passHash) {
          if (String(sr[5]) !== 'AKTIF') throw new Error('Akun staf Anda sedang dinonaktifkan oleh Owner.');
          let parsed = null;
          if (sr[9]) { try { parsed = JSON.parse(String(sr[9])); } catch (e) {} }
          const permissions = normalizePermissions(parsed, false);
          const logoFileId = String(ownerRow[17] || '');
          const token = Utilities.getUuid();
          const sessionObj = {
            token: token,
            notarisId: String(sr[0]),
            namaNotaris: String(sr[1]),
            namaNotarisPpat: String(ownerRow[16] || ownerRow[1] || ''),
            alamatKantor: String(ownerRow[19] || ''),
            emailNotaris: String(sr[6] || ownerRow[20] || ''),
            noWa: String(sr[7] || ownerRow[21] || ''),
            username: String(sr[2]),
            role: String(sr[4] || 'Staf / Karyawan'),
            isOwner: false,
            parentNotarisId: String(ownerRow[0]),
            rootFolderId: String(ownerRow[6]),
            dbMasterId: String(ownerRow[7]),
            dbDetailId: String(ownerRow[8]),
            dbLogsId: String(ownerRow[9]),
            berkasFolderId: String(ownerRow[10]),
            pendingFolderId: String(ownerRow[11]),
            expiredAt: ownerExp,
            sisaHari: sisaHariStaff,
            isExpired: isExpiredStaff,
            quotaLimitMb: Number(ownerRow[14]) || 1024,
            logoFileId: logoFileId,
            permissions: permissions
          };
          CacheService.getScriptCache().put('SESI_' + token, JSON.stringify(sessionObj), 21600);
          return { success: true, session: sessionObj, logoDataUrl: getLogoDataUrlById(logoFileId), maintenanceConfig: getMaintenancePublicConfigGAS(), latestMaintStatus: getLatestMaintStatusForNotaris(sessionObj.parentNotarisId || sessionObj.notarisId, sessionObj.username) };
        }
      }
    }
  }

  throw new Error('Username atau kata sandi salah.');
}

function logoutToken(token) {
  if (token) CacheService.getScriptCache().remove('SESI_' + token);
  return { success: true };
}

/**
 * Update Password Sendiri untuk Owner Notaris (DB_GLOBAL_AUTH) maupun Staf/Karyawan (DB_MASTER -> Staff_Users) + Opsi Kirim Email
 */
function updateOwnPasswordGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role === 'Developer') {
    throw new Error('Gunakan menu Ganti Password Developer.');
  }
  const oldPassword = String(payload.oldPassword || '');
  const newPassword = String(payload.newPassword || '');
  const sendEmail = Boolean(payload.sendEmail);

  if (!oldPassword) throw new Error('Kata sandi lama wajib diisi.');
  if (newPassword.length < 6) throw new Error('Kata sandi baru minimal 6 karakter.');

  return runWithLock(function() {
    const oldHash = hashPassword(oldPassword);
    const newHash = hashPassword(newPassword);
    let userNameDisplay = session.namaNotaris;
    let userLogin = session.username;
    let targetEmail = String(session.emailNotaris || '').trim();
    let updatedInStaffSheet = false;

    if (!session.isOwner && session.dbMasterId) {
      const masterSS = SpreadsheetApp.openById(session.dbMasterId);
      const sStaff = ensureStaffUsersSheet(masterSS);
      const sRows = sStaff.getDataRange().getValues();
      for (let i = 1; i < sRows.length; i++) {
        if (String(sRows[i][0]) === String(session.notarisId)) {
          if (String(sRows[i][3]) !== oldHash) throw new Error('Kata sandi lama tidak sesuai.');
          sStaff.getRange(i + 1, 4).setValue(newHash);
          userNameDisplay = String(sRows[i][1]);
          userLogin = String(sRows[i][2]);
          targetEmail = String(sRows[i][6] || targetEmail).trim();
          updatedInStaffSheet = true;
          break;
        }
      }
    }

    if (!updatedInStaffSheet) {
      const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
      const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
      const rows = sheet.getDataRange().getValues();
      let targetRowIdx = -1;
      let userRow = null;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(session.notarisId)) {
          targetRowIdx = i + 1;
          userRow = rows[i];
          break;
        }
      }
      if (targetRowIdx === -1 || !userRow) throw new Error('Akun pengguna tidak ditemukan.');
      if (String(userRow[3]) !== oldHash) throw new Error('Kata sandi lama tidak sesuai.');

      sheet.getRange(targetRowIdx, 4).setValue(newHash);
      userNameDisplay = String(userRow[1]);
      userLogin = String(userRow[2]);
      targetEmail = String(userRow[20] || targetEmail).trim();
    }

    let emailSent = false;
    if (sendEmail && targetEmail && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        targetEmail,
        'Konfirmasi Perubahan Kata Sandi Akun — DN Smart',
        'KEAMANAN AKUN & KATA SANDI',
        'Kata Sandi Akun Anda Berhasil Diperbarui',
        'Yth. <strong>' + userNameDisplay + '</strong>,<br/>Kata sandi untuk akun <strong>DN Smart</strong> Anda baru saja diperbarui. Berikut ringkasan informasi akun Anda:',
        [
          { label: 'Nama Pengguna', value: userNameDisplay },
          { label: 'Username Login', value: userLogin },
          { label: 'Kata Sandi Baru', value: newPassword },
          { label: 'Waktu Perubahan', value: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm') }
        ],
        'Harap simpan kata sandi baru Anda dengan aman dan jangan bagikan kepada pihak yang tidak berkepentingan.'
      );
      emailSent = true;
    }

    return {
      success: true,
      emailSent: emailSent,
      message: emailSent
        ? 'Kata sandi berhasil diperbarui & notifikasi terkirim ke ' + targetEmail + '.'
        : 'Kata sandi berhasil diperbarui.'
    };
  });
}

/**
 * Pulihkan sesi aktif saat halaman di-refresh (selama belum melewati batas 1,5 jam / cache server)
 */
function resumeSessionGAS(token) {
  if (!token) throw new Error('Token sesi kosong.');
  const raw = CacheService.getScriptCache().get('SESI_' + token);
  if (!raw) throw new Error('Sesi telah berakhir. Silakan login kembali.');
  const sessionObj = JSON.parse(raw);
  // Perpanjang TTL cache server saat sesi dipulihkan
  CacheService.getScriptCache().put('SESI_' + token, JSON.stringify(sessionObj), 21600);
  const logoDataUrl = getLogoDataUrlById(sessionObj.logoFileId);
  if (sessionObj.expiredAt) {
    sessionObj.sisaHari = calcSisaHariFromDateStr(sessionObj.expiredAt);
    const tzRes = Session.getScriptTimeZone();
    const todayRes = Utilities.formatDate(new Date(), tzRes, 'yyyy-MM-dd');
    sessionObj.isExpired = Boolean(sessionObj.expiredAt < todayRes);
  }
  return {
    success: true,
    session: sessionObj,
    logoDataUrl: logoDataUrl,
    maintenanceConfig: sessionObj.role === 'Developer' ? null : getMaintenancePublicConfigGAS(),
    latestMaintStatus: sessionObj.role === 'Developer' ? null : getLatestMaintStatusForNotaris(sessionObj.parentNotarisId || sessionObj.notarisId, sessionObj.username)
  };
}


/**
 * Mencatat log akun yang sudah membaca / klik silang (x) notifikasi jatuh tempo atau kuota cloud
 */
function logNotificationAckGAS(token, notifType, detail) {
  const session = getSessionFromToken(token);
  if (!session || session.role === 'Developer') return { success: false };
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (!authDbId) return { success: false };

  return runWithLock(function() {
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const officeId = session.parentNotarisId || session.notarisId;
    const officeName = session.namaNotarisPpat || session.namaNotaris || '-';
    const nType = String(notifType || 'MASA_AKTIF');
    const uName = String(session.username || '').toLowerCase();
    const ackRows = sheets.sAck.getDataRange().getValues();
    let hitRow = -1;
    for (let i = 1; i < ackRows.length; i++) {
      if (String(ackRows[i][1]) === String(officeId) &&
          String(ackRows[i][3]).toLowerCase() === uName &&
          String(ackRows[i][6]) === nType) {
        hitRow = i + 1;
        break;
      }
    }
    const rowVals = [
      'ACK-' + Date.now(),
      officeId,
      officeName,
      session.username,
      session.namaNotaris,
      session.role,
      nType,
      String(detail || ''),
      nowStr
    ];
    if (hitRow !== -1) {
      sheets.sAck.getRange(hitRow, 1, 1, 9).setValues([rowVals]);
    } else {
      sheets.sAck.appendRow(rowVals);
    }
    return { success: true };
  });
}

/**
 * Owner mengirim konfirmasi & bukti pembayaran perpanjangan pemeliharaan ke Developer
 */
function submitMaintenanceRenewalGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (!session) {
    throw new Error('Sesi tidak valid. Silakan login kembali.');
  }
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (!authDbId) throw new Error('Database Auth belum siap.');

  return runWithLock(function() {
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const reqId = 'MNT-' + Date.now();

    let buktiFileId = '';
    let buktiUrl = '';
    if (payload.buktiData && payload.buktiData.base64) {
      const rootId = getScriptProp('DN_SMART_ROOT_ID');
      const targetFolder = session.rootFolderId ? DriveApp.getFolderById(session.rootFolderId) : DriveApp.getFolderById(rootId);
      const decoded = Utilities.base64Decode(payload.buktiData.base64);
      const mime = payload.buktiData.mimeType || 'image/png';
      const blob = Utilities.newBlob(decoded, mime, 'BUKTI_MNT_' + session.notarisId + '_' + Date.now() + '_' + (payload.buktiData.name || 'bukti.png'));
      const f = targetFolder.createFile(blob);
      buktiFileId = f.getId();
      buktiUrl = f.getUrl();
    }

    const paketLabel = String(payload.paketLabel || '1 Bulan');
    const months = Math.max(1, Number(payload.months) || 1);
    const nominal = Number(payload.nominal) || 0;
    const bankTujuan = String(payload.bankTujuan || 'QRIS');
    const catatan = String(payload.catatan || '').trim();

    const parentOfficeId = String(session.parentNotarisId || session.notarisId || '');
    sheets.sReq.appendRow([
      reqId,
      parentOfficeId,
      session.namaNotarisPpat || session.namaNotaris,
      session.namaNotaris + ' (@' + session.username + ' • ' + session.role + ')',
      paketLabel,
      months,
      nominal,
      bankTujuan,
      catatan,
      buktiFileId,
      buktiUrl,
      'PENDING',
      nowStr,
      '',
      ''
    ]);

    const cfg = getMaintenanceConfigObj();
    if (cfg.devEmail && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        cfg.devEmail,
        'Konfirmasi Perpanjangan Pemeliharaan — ' + (session.namaNotarisPpat || session.namaNotaris) + ' (' + reqId + ')',
        'KONFIRMASI PERPANJANGAN PEMELIHARAAN',
        'Permintaan Perpanjangan Baru Masuk',
        'Kantor Notaris berikut baru saja mengirimkan konfirmasi pembayaran pemeliharaan sistem <strong>DN Smart</strong>:',
        [
          { label: 'ID Request', value: reqId },
          { label: 'ID & Nama Kantor', value: session.notarisId + ' — ' + (session.namaNotarisPpat || session.namaNotaris) },
          { label: 'Paket Dipilih', value: paketLabel + ' (' + months + ' Bulan)' },
          { label: 'Nominal', value: 'Rp ' + Math.round(nominal).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.') },
          { label: 'Metode / Tujuan', value: bankTujuan },
          { label: 'Catatan', value: catatan || '-' },
          { label: 'Bukti Transfer', value: buktiUrl ? ('<a href="' + buktiUrl + '">Lihat Bukti di Drive</a>') : 'Tidak dilampirkan' }
        ],
        'Silakan buka Panel Developer → Tab Kontrol Masa Aktif untuk memeriksa bukti dan klik ACC & Perpanjang.'
      );
    }

    return {
      success: true,
      reqId: reqId,
      message: 'Konfirmasi perpanjangan (' + reqId + ') berhasil dikirim ke Developer. Mohon tunggu verifikasi.'
    };
  });
}

function calcNameSimilarityPct(a, b) {
  const clean = s => String(s || '').toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
  const s1 = clean(a);
  const s2 = clean(b);
  if (!s1 || !s2) return 0;
  if (s1 === s2 || s2.indexOf(s1) !== -1 || s1.indexOf(s2) !== -1) return 100;

  // Token overlap + Bigram Dice similarity (ambil nilai tertinggi)
  const t1 = s1.split(' ').filter(Boolean);
  const t2 = s2.split(' ').filter(Boolean);
  let tokenMatches = 0;
  t1.forEach(w => { if (t2.some(x => x === w || x.indexOf(w) !== -1 || w.indexOf(x) !== -1)) tokenMatches++; });
  const tokenPct = Math.round((tokenMatches / Math.max(1, Math.min(t1.length, t2.length))) * 100);

  const bigrams = str => {
    const out = [];
    const compact = str.replace(/\s+/g, '');
    for (let i = 0; i < compact.length - 1; i++) out.push(compact.slice(i, i + 2));
    return out;
  };
  const b1 = bigrams(s1);
  const b2 = bigrams(s2);
  if (!b1.length || !b2.length) return tokenPct;
  let inter = 0;
  const b2Copy = b2.slice();
  b1.forEach(bg => {
    const idx = b2Copy.indexOf(bg);
    if (idx !== -1) { inter++; b2Copy.splice(idx, 1); }
  });
  const dicePct = Math.round((2 * inter / (b1.length + b2.length)) * 100);
  return Math.max(tokenPct, dicePct);
}

/**
 * Lupa Password: Validasi Username + Email cocok + Kemiripan Nama minimal 50%, lalu kirim sandi sementara ke email
 */
function forgotPasswordResetGAS(payload) {
  const username = String(payload && payload.username || '').trim().toLowerCase();
  const fullName = String(payload && payload.fullName || '').trim();
  const email = String(payload && payload.email || '').trim().toLowerCase();

  if (!username || !fullName || !email) {
    throw new Error('Username, Nama Lengkap/Kantor, dan Email wajib diisi semua.');
  }
  if (email.indexOf('@') === -1) {
    throw new Error('Format alamat email tidak valid.');
  }

  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  if (!authDbId) throw new Error('Database Auth belum siap.');

  return runWithLock(function() {
    const authSS = SpreadsheetApp.openById(authDbId);
    const uSheet = authSS.getSheetByName('Users_Notaris');
    const uRows = uSheet.getDataRange().getValues();
    const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
    let tempPwd = '';
    for (let k = 0; k < 8; k++) tempPwd += chars.charAt(Math.floor(Math.random() * chars.length));
    const tempHash = hashPassword(tempPwd);

    // 1. Cek di Users_Notaris (Owner / Legacy)
    for (let i = 1; i < uRows.length; i++) {
      const r = uRows[i];
      if (String(r[2]).trim().toLowerCase() === username) {
        const regEmail = String(r[20] || '').trim().toLowerCase();
        if (!regEmail) throw new Error('Akun ini belum memiliki email terdaftar. Hubungi Developer untuk reset sandi.');
        if (regEmail !== email) throw new Error('Email yang dimasukkan tidak cocok dengan email terdaftar pada akun ini.');

        const sim1 = calcNameSimilarityPct(fullName, String(r[1] || ''));
        const sim2 = calcNameSimilarityPct(fullName, String(r[16] || ''));
        const bestSim = Math.max(sim1, sim2);
        if (bestSim < 50) {
          throw new Error('Nama yang dimasukkan kurang cocok dengan data akun (kemiripan ' + bestSim + '%, minimal 50%).');
        }

        uSheet.getRange(i + 1, 4).setValue(tempHash);
        sendNotarisNotificationEmail(
          regEmail,
          'Reset Kata Sandi (Lupa Password) — DN Smart (@' + username + ')',
          'RESET KATA SANDI AKUN',
          'Kata Sandi Sementara Akun Anda',
          'Yth. <strong>' + String(r[16] || r[1]) + '</strong>,<br/>Permintaan reset kata sandi untuk akun Anda telah terverifikasi. Gunakan kata sandi sementara berikut untuk masuk:',
          [
            { label: 'Username', value: username },
            { label: 'Kata Sandi Baru', value: tempPwd }
          ],
          'Demi keamanan, segera ganti kata sandi sementara ini setelah Anda berhasil masuk melalui menu Profil / Ganti Password.'
        );
        return { success: true, message: 'Verifikasi berhasil! Kata sandi baru telah dikirim ke email ' + regEmail + '.' };
      }
    }

    // 2. Cek di Staff_Routing -> Staff_Users
    const sRoute = authSS.getSheetByName('Staff_Routing');
    if (sRoute && sRoute.getLastRow() > 1) {
      const rRows = sRoute.getRange(1, 1, sRoute.getLastRow(), 4).getValues();
      for (let i = 1; i < rRows.length; i++) {
        if (String(rRows[i][0]).trim().toLowerCase() === username) {
          const dbMasterId = String(rRows[i][2] || '');
          if (!dbMasterId) break;
          const mSS = SpreadsheetApp.openById(dbMasterId);
          const sSt = mSS.getSheetByName('Staff_Users');
          if (!sSt || sSt.getLastRow() <= 1) break;
          const stRows = sSt.getDataRange().getValues();
          for (let j = 1; j < stRows.length; j++) {
            if (String(stRows[j][2]).trim().toLowerCase() === username) {
              const regEmail = String(stRows[j][6] || '').trim().toLowerCase();
              if (!regEmail) throw new Error('Akun karyawan ini belum memiliki email terdaftar. Hubungi Owner atau Developer.');
              if (regEmail !== email) throw new Error('Email yang dimasukkan tidak cocok dengan email terdaftar pada akun ini.');

              const bestSim = calcNameSimilarityPct(fullName, String(stRows[j][1] || ''));
              if (bestSim < 50) {
                throw new Error('Nama yang dimasukkan kurang cocok dengan data akun (kemiripan ' + bestSim + '%, minimal 50%).');
              }

              sSt.getRange(j + 1, 4).setValue(tempHash);
              sendNotarisNotificationEmail(
                regEmail,
                'Reset Kata Sandi (Lupa Password) — DN Smart (@' + username + ')',
                'RESET KATA SANDI KARYAWAN',
                'Kata Sandi Sementara Akun Anda',
                'Yth. <strong>' + String(stRows[j][1]) + '</strong>,<br/>Permintaan reset kata sandi untuk akun karyawan Anda telah terverifikasi. Gunakan kata sandi sementara berikut untuk masuk:',
                [
                  { label: 'Username', value: username },
                  { label: 'Kata Sandi Baru', value: tempPwd }
                ],
                'Demi keamanan, segera ganti kata sandi setelah Anda berhasil masuk.'
              );
              return { success: true, message: 'Verifikasi berhasil! Kata sandi baru telah dikirim ke email ' + regEmail + '.' };
            }
          }
        }
      }
    }

    throw new Error('Username tidak ditemukan.');
  });
}
