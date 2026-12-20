// =====================================================================
// FILE: 4_Pengaturan_Staf.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE 1 (TAHAP UPGRADE B) : 4_Pengaturan_Staf.gs
// FUNGSI                   : Menu 4 (Khusus Owner Notaris) - Profil Kantor
//                            & Logo, CRUD + Hapus Permanen Akun Karyawan,
//                            Matriks Izin RBAC, Email Konfirmasi, & 10 Log
// =====================================================================

function assertOwnerSession(session) {
  if (!session || !session.isOwner) {
    throw new Error('Akses ditolak. Fitur ini hanya untuk Owner Notaris.');
  }
}

/**
 * Ambil Profil Kantor Owner + Daftar Akun Karyawan terikat
 */
function getStaffAndOfficeMenu4GAS(token) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  const authSS = SpreadsheetApp.openById(authDbId);
  const authSheet = authSS.getSheetByName('Users_Notaris');
  if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(authSheet);
  const authRows = authSheet.getDataRange().getValues();

  let office = null;
  const legacyStaffRows = [];
  for (let i = 1; i < authRows.length; i++) {
    const r = authRows[i];
    if (String(r[0]) === session.notarisId) {
      office = {
        notarisId: String(r[0]),
        namaNotaris: String(r[1]),
        namaNotarisPpat: String(r[16] || r[1] || ''),
        alamatKantor: String(r[19] || ''),
        emailNotaris: String(r[20] || ''),
        noWa: String(r[21] || ''),
        hasLogo: Boolean(r[17]),
        maxStaffLimit: (function() { const ml = Number(r[22]); return (!isNaN(ml) && ml >= 1) ? Math.floor(ml) : 5; })()
      };
    } else if (String(r[5]) === session.notarisId && String(r[0]) !== session.notarisId) {
      legacyStaffRows.push({ rowIndex: i + 1, row: r });
    }
  }

  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const sStaff = typeof ensureStaffUsersSheet === 'function'
    ? ensureStaffUsersSheet(masterSS)
    : masterSS.getSheetByName('Staff_Users');

  // Auto-migrasi akun staf lama dari DB_GLOBAL_AUTH ke DB_MASTER -> Staff_Users
  if (legacyStaffRows.length > 0 && sStaff) {
    const existingRows = sStaff.getDataRange().getValues();
    const existingIds = {};
    for (let k = 1; k < existingRows.length; k++) existingIds[String(existingRows[k][0])] = true;
    legacyStaffRows.forEach(item => {
      const lr = item.row;
      if (!existingIds[String(lr[0])]) {
        const nextR = sStaff.getLastRow() + 1;
        sStaff.getRange(nextR, 8).setNumberFormat('@');
        sStaff.getRange(nextR, 1, 1, 10).setValues([[
          String(lr[0]), String(lr[1]), String(lr[2]), String(lr[3]), String(lr[4] || 'Staf / Karyawan'),
          String(lr[12] || 'AKTIF'), String(lr[20] || ''), String(lr[21] || ''),
          String(lr[15] || ''), String(lr[18] || '')
        ]]);
      }
      if (typeof upsertStaffRouting === 'function') {
        upsertStaffRouting(authSS, String(lr[2]), session.notarisId, session.dbMasterId, String(lr[0]));
      }
    });
    for (let m = legacyStaffRows.length - 1; m >= 0; m--) {
      authSheet.deleteRow(legacyStaffRows[m].rowIndex);
    }
  }

  const staffList = [];
  if (sStaff && sStaff.getLastRow() > 1) {
    const sRows = sStaff.getRange(1, 1, sStaff.getLastRow(), 10).getValues();
    for (let i = 1; i < sRows.length; i++) {
      const sr = sRows[i];
      let parsedPerms = null;
      if (sr[9]) { try { parsedPerms = JSON.parse(String(sr[9])); } catch (e) {} }
      const perms = typeof normalizePermissions === 'function'
        ? normalizePermissions(parsedPerms, false)
        : (parsedPerms || getDefaultStaffPermissions());
      staffList.push({
        staffId: String(sr[0]),
        nama: String(sr[1]),
        username: String(sr[2]),
        role: String(sr[4] || 'Staf / Karyawan'),
        status: String(sr[5] || 'AKTIF'),
        email: String(sr[6] || ''),
        noWa: String(sr[7] || ''),
        createdAt: String(sr[8] || ''),
        permissions: perms
      });
    }
  }

  const sPicDef = ensurePicDefaultsSheetM4_(masterSS);
  const picDefaults = [];
  if (sPicDef && sPicDef.getLastRow() > 1) {
    const pRows = sPicDef.getDataRange().getValues();
    for (let i = 1; i < pRows.length; i++) {
      picDefaults.push({
        defaultId: String(pRows[i][0] || ''),
        category: String(pRows[i][1] || ''),
        scopeName: String(pRows[i][2] || ''),
        picStaffId: String(pRows[i][3] || ''),
        picName: String(pRows[i][4] || ''),
        updatedAt: String(pRows[i][5] || '')
      });
    }
  }
  // Gabungkan template nama akta standar + uraian pekerjaan unik dari Order_Scopes (1 sumber)
  const scopeSet = {};
  ['AJB (Akta Jual Beli)', 'SKMHT', 'APHT', 'APHB', 'PK (Perjanjian Kredit)', 'PPJB', 'PH (Pelepasan Hak)', 'KUM (Kuasa Menjual)', 'BBG', 'CESSIE', 'BORTOGH', 'Fidusia', 'PG (Personal Guarantee)', 'CG (Corporate Guarantee)', 'APHT', 'SKMHT', 'PK (Perjanjian Kredit)', 'Kuasa Menjual', 'PPJB', 'Roya', 'Balik Nama', 'Hibah / Waris / Tukar Menukar', 'Akta Pendirian / Perubahan PT', 'Perizinan / Legalitas', 'Pengecekan Sertifikat', 'Waarmeking', 'Legalisasi', 'WTO'].forEach(function(n) { scopeSet[n] = true; });
  try {
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const sSc = detailSS.getSheetByName('Order_Scopes');
    if (sSc && sSc.getLastRow() > 1) {
      const scVals = sSc.getRange(2, 4, sSc.getLastRow() - 1, 1).getValues();
      scVals.forEach(function(rv) {
        const nm = String(rv[0] || '').trim();
        if (nm) scopeSet[nm] = true;
      });
    }
  } catch (e) {}
  const knownScopeNames = Object.keys(scopeSet).sort();

  let registerConfigs = [];
  let voidQueue = [];
  if (typeof ensureRegisterSheets_ === 'function') {
    const rs = ensureRegisterSheets_(masterSS);
    if (rs.sCfg.getLastRow() > 1) {
      const tzCfg = Session.getScriptTimeZone() || 'Asia/Jakarta';
      const cRows = rs.sCfg.getDataRange().getValues();
      for (let i = 1; i < cRows.length; i++) {
        const rtCfg = String(cRows[i][0] || '').trim().toUpperCase();
        const rpCfg = (typeof normalizePeriodCell_ === 'function')
          ? normalizePeriodCell_(cRows[i][2], rtCfg, tzCfg)
          : (cRows[i][2] instanceof Date ? Utilities.formatDate(cRows[i][2], tzCfg, rtCfg === 'PPAT' ? 'yyyy' : 'yyyy-MM') : String(cRows[i][2] || ''));
        registerConfigs.push({
          regType: rtCfg,
          aktaType: String(cRows[i][1] || ''),
          regPeriod: rpCfg,
          lastNumber: Number(cRows[i][3] || 0),
          updatedAt: String(cRows[i][4] || '')
        });
      }
    }
    if (rs.sVoid.getLastRow() > 1) {
      const vRows = rs.sVoid.getDataRange().getValues();
      for (let i = 1; i < vRows.length; i++) {
        if (String(vRows[i][6] || '').toUpperCase() === 'OPEN') {
          voidQueue.push({
            voidId: String(vRows[i][0] || ''),
            regType: String(vRows[i][1] || ''),
            aktaType: String(vRows[i][2] || ''),
            regPeriod: String(vRows[i][3] || ''),
            regNumber: Number(vRows[i][4] || 0),
            deletedOrderId: String(vRows[i][5] || '')
          });
        }
      }
    }
  }
  return { office: office, staffList: staffList, picDefaults: picDefaults, knownScopeNames: knownScopeNames, registerConfigs: registerConfigs, voidQueue: voidQueue, maxStaffLimit: (office && office.maxStaffLimit) ? office.maxStaffLimit : 5 };
}

/**
 * Ambil maksimal 10 log aktivitas terakhir milik karyawan tertentu dari DB_LOGS
 */
function getStaffLast10LogsGAS(token, staffUsername, staffName) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  const logsSS = SpreadsheetApp.openById(session.dbLogsId);
  const sLogs = logsSS.getSheetByName('Activity_Logs');
  if (!sLogs || sLogs.getLastRow() <= 1) return [];

  const rows = sLogs.getDataRange().getValues();
  const uKey = String(staffUsername || '').toLowerCase();
  const nKey = String(staffName || '').toLowerCase();
  const matched = [];

  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const actor = String(r[3] || '').toLowerCase();
    const note = String(r[5] || '').toLowerCase();
    if ((uKey && (actor.indexOf(uKey) > -1 || note.indexOf(uKey) > -1)) || (nKey && actor.indexOf(nKey) > -1)) {
      matched.push({
        id: String(r[0]),
        orderId: String(r[1]),
        timestamp: String(r[2]),
        actor: String(r[3]),
        action: String(r[4]),
        note: String(r[5] || '')
      });
      if (matched.length >= 10) break;
    }
  }
  return matched;
}

/**
 * Update Profil Kantor, Nama Notaris/PPAT, Alamat, Email, WA(0), & Logo
 */
/**
 * Ambil riwayat log penghapusan permanen order (khusus Owner) dari DB_LOGS
 */
function getDeletionLogsOwnerGAS(token) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  const logsSS = SpreadsheetApp.openById(session.dbLogsId);
  const sLogs = logsSS.getSheetByName('Activity_Logs');
  if (!sLogs || sLogs.getLastRow() <= 1) return [];

  const rows = sLogs.getDataRange().getValues();
  const matched = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const action = String(r[4] || '');
    if (action === 'HAPUS PERMANEN ORDER' || action.indexOf('HAPUS PERMANEN') > -1) {
      matched.push({
        id: String(r[0]),
        orderId: String(r[1]),
        timestamp: String(r[2]),
        actor: String(r[3]),
        action: action,
        note: String(r[5] || '')
      });
      if (matched.length >= 50) break;
    }
  }
  return matched;
}

function updateOfficeProfileMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = sheet.getDataRange().getValues();

    let ownerRowIdx = -1;
    let logoFileId = session.logoFileId || '';
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === session.notarisId) {
        ownerRowIdx = i + 1;
        logoFileId = String(rows[i][17] || '');
        break;
      }
    }
    if (ownerRowIdx === -1) throw new Error('Data Owner tidak ditemukan.');

    if (payload.logoData && payload.logoData.base64) {
      const rootFolder = DriveApp.getFolderById(session.rootFolderId);
      const dbIt = rootFolder.getFoldersByName('00_DATABASE');
      const targetFolder = dbIt.hasNext() ? dbIt.next() : rootFolder;
      const decoded = Utilities.base64Decode(payload.logoData.base64);
      const mime = payload.logoData.mimeType || 'image/png';
      const ext = mime.indexOf('jpeg') > -1 || mime.indexOf('jpg') > -1 ? 'jpg' : 'png';
      const blob = Utilities.newBlob(decoded, mime, 'LOGO_' + session.notarisId + '_' + Date.now() + '.' + ext);
      logoFileId = targetFolder.createFile(blob).getId();
    }

    const noWa = String(payload.noWa || '').replace(/[^\d+]/g, '');
    const emailNotaris = String(payload.emailNotaris || '').trim().toLowerCase();
    const namaNotaris = String(payload.namaNotaris || session.namaNotaris).trim();
    const namaPpat = String(payload.namaNotarisPpat || namaNotaris).trim();
    const alamat = String(payload.alamatKantor || '').trim();

    sheet.getRange(ownerRowIdx, 2).setValue(namaNotaris);
    sheet.getRange(ownerRowIdx, 17).setValue(namaPpat);
    sheet.getRange(ownerRowIdx, 18).setValue(logoFileId);
    sheet.getRange(ownerRowIdx, 20).setValue(alamat);
    sheet.getRange(ownerRowIdx, 21).setValue(emailNotaris);
    sheet.getRange(ownerRowIdx, 22).setNumberFormat('@');
    sheet.getRange(ownerRowIdx, 22).setValue(noWa);

    if (emailNotaris && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        emailNotaris,
        'Konfirmasi Pembaruan Profil Kantor Notaris — DN Smart',
        'PEMBARUAN PROFIL KANTOR',
        'Profil Kantor & Kop Cetakan Diperbarui',
        'Yth. <strong>' + namaPpat + '</strong>,<br/>Informasi profil kantor dan kop surat PDF Anda pada <strong>DN Smart</strong> telah berhasil diperbarui:',
        [
          { label: 'Nama Kantor', value: namaNotaris },
          { label: 'Nama Notaris & PPAT', value: namaPpat },
          { label: 'Alamat Kantor', value: alamat || '-' },
          { label: 'No. WhatsApp', value: noWa || '-' },
          { label: 'Email Resmi', value: emailNotaris }
        ]
      );
    }

    const newLogoDataUrl = typeof getLogoDataUrlById === 'function' ? getLogoDataUrlById(logoFileId) : '';
    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, 'KANTOR', 'UPDATE PROFIL KANTOR', 'Memperbarui profil/logo kantor: ' + namaNotaris);
    }
    return {
      success: true,
      logoDataUrl: newLogoDataUrl,
      office: { namaNotaris: namaNotaris, namaNotarisPpat: namaPpat, alamatKantor: alamat, emailNotaris: emailNotaris, noWa: noWa },
      message: 'Profil kantor & logo berhasil diperbarui (+ notifikasi email terkirim).'
    };
  });
}

/**
 * Tambah atau Edit Akun Karyawan di DB_MASTER -> Staff_Users + Matriks Izin RBAC + Kirim Email Konfirmasi
 */
function saveStaffAccountMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sStaff = typeof ensureStaffUsersSheet === 'function'
      ? ensureStaffUsersSheet(masterSS)
      : masterSS.getSheetByName('Staff_Users');
    const rows = sStaff.getDataRange().getValues();

    const isEdit = Boolean(payload.staffId);
    const nama = String(payload.nama || '').trim();
    const username = String(payload.username || '').trim().toLowerCase();
    const password = String(payload.password || '');
    const email = String(payload.email || '').trim().toLowerCase();
    const noWa = String(payload.noWa || '').replace(/[^\d+]/g, '');
    const status = payload.status === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';
    const perms = typeof normalizePermissions === 'function'
      ? normalizePermissions(payload.permissions, false)
      : (payload.permissions || getDefaultStaffPermissions());
    perms.isOwner = false;
    perms.menus.menu4 = false;

    if (!nama || !username) throw new Error('Nama dan username karyawan wajib diisi.');
    if (!isEdit && password.length < 6) throw new Error('Kata sandi minimal 6 karakter untuk karyawan baru.');

    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const authSS = SpreadsheetApp.openById(authDbId);
    const authRows = authSS.getSheetByName('Users_Notaris').getDataRange().getValues();
    let maxStaffLimit = 5;
    const ownerOfficeId = String(session.parentNotarisId || session.notarisId || '');
    for (let a = 1; a < authRows.length; a++) {
      if (String(authRows[a][0]) === ownerOfficeId || String(authRows[a][5]) === ownerOfficeId) {
        const rawLim = Number(authRows[a][22]);
        if (!isNaN(rawLim) && rawLim >= 1) maxStaffLimit = Math.floor(rawLim);
      }
      if (String(authRows[a][2]).trim().toLowerCase() === username) {
        throw new Error('Username "' + username + '" sudah terdaftar sebagai akun utama.');
      }
    }
    if (!isEdit) {
      let existingStaffCount = 0;
      for (let sc = 1; sc < rows.length; sc++) {
        if (rows[sc][0]) existingStaffCount++;
      }
      if (existingStaffCount >= maxStaffLimit) {
        throw new Error('Batas maksimal akun karyawan (' + maxStaffLimit + ' akun) telah tercapai. Hubungi Developer untuk menambah kuota akun karyawan.');
      }
    }
    if (typeof ensureStaffRoutingSheet === 'function') {
      const sRoute = ensureStaffRoutingSheet(authSS);
      const rRows = sRoute.getDataRange().getValues();
      for (let r = 1; r < rRows.length; r++) {
        if (String(rRows[r][0]).trim().toLowerCase() === username) {
          if (!isEdit || String(rRows[r][3]) !== String(payload.staffId)) {
            throw new Error('Username "' + username + '" sudah dipakai akun staf lain.');
          }
        }
      }
    }

    let targetRowIdx = -1;
    for (let i = 1; i < rows.length; i++) {
      if (isEdit && String(rows[i][0]) === String(payload.staffId)) {
        targetRowIdx = i + 1;
      }
      if (String(rows[i][2]).trim().toLowerCase() === username) {
        if (!isEdit || String(rows[i][0]) !== String(payload.staffId)) {
          throw new Error('Username "' + username + '" sudah dipakai akun staf lain di kantor ini.');
        }
      }
    }

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const permsStr = JSON.stringify(perms);

    let savedStaffId = String(payload.staffId || '');
    if (isEdit) {
      if (targetRowIdx === -1) throw new Error('Akun karyawan tidak ditemukan.');
      sStaff.getRange(targetRowIdx, 2).setValue(nama);
      sStaff.getRange(targetRowIdx, 3).setValue(username);
      if (password && password.length >= 6) {
        sStaff.getRange(targetRowIdx, 4).setValue(hashPassword(password));
      }
      sStaff.getRange(targetRowIdx, 6).setValue(status);
      sStaff.getRange(targetRowIdx, 7).setValue(email);
      sStaff.getRange(targetRowIdx, 8).setNumberFormat('@');
      sStaff.getRange(targetRowIdx, 8).setValue(noWa);
      sStaff.getRange(targetRowIdx, 10).setValue(permsStr);
    } else {
      savedStaffId = 'STF-' + Math.floor(1000 + Math.random() * 9000);
      const newRow = sStaff.getLastRow() + 1;
      sStaff.getRange(newRow, 8).setNumberFormat('@');
      sStaff.getRange(newRow, 1, 1, 10).setValues([[
        savedStaffId, nama, username, hashPassword(password), 'Staf / Karyawan',
        status, email, noWa, nowStr, permsStr
      ]]);
    }
    if (typeof upsertStaffRouting === 'function') {
      upsertStaffRouting(authSS, username, session.notarisId, session.dbMasterId, savedStaffId);
    }

    const menuLabels = ['menu1', 'menu2', 'menu3'].filter(m => perms.menus[m]).map(m => m.toUpperCase()).join(', ') || 'Tidak ada';
    const actLabels = [
      perms.actions.canView ? 'Cek/Lihat' : '',
      perms.actions.canEdit ? 'Edit' : '',
      perms.actions.canFinalizePending ? 'Finalkan Pending' : '',
      perms.actions.canUploadFile ? 'Upload Berkas' : '',
      perms.actions.canDownloadFile ? 'Download Watermark' : '',
      perms.actions.canManageBox ? 'Kelola Box' : '',
      perms.actions.canDeletePermanent ? 'Hapus Permanen' : '',
      perms.actions.canPrintPdf ? 'Cetak PDF' : ''
    ].filter(Boolean).join(', ') || 'Terbatas';

    if (email && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        email,
        (isEdit ? 'Pembaruan Izin & Akun Staf ' : 'Akun Staf Baru ') + '— ' + (session.namaNotarisPpat || session.namaNotaris),
        isEdit ? 'PEMBARUAN AKUN KARYAWAN' : 'AKUN KARYAWAN BARU',
        isEdit ? 'Konfirmasi Perubahan Akun & Hak Akses' : 'Selamat Bergabung di Tim Notaris',
        'Yth. <strong>' + nama + '</strong>,<br/>Akun staf Anda pada kantor <strong>' + (session.namaNotarisPpat || session.namaNotaris) + '</strong> telah ' + (isEdit ? 'diperbarui' : 'dibuat') + ' oleh Owner Notaris:',
        [
          { label: 'Nama Karyawan', value: nama },
          { label: 'Username Login', value: username },
          { label: 'Kata Sandi', value: password ? password : '(Tetap menggunakan sandi lama)' },
          { label: 'Role / Jabatan', value: perms.rolePreset || 'Custom' },
          { label: 'Status Akun', value: status },
          { label: 'Akses Menu', value: menuLabels },
          { label: 'Hak Aksi', value: actLabels }
        ]
      );
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, 'STAF', isEdit ? 'EDIT AKUN STAF' : 'TAMBAH AKUN STAF', nama + ' (@' + username + ') | Role: ' + (perms.rolePreset || 'Custom') + ' | Status: ' + status);
    }
    return { success: true, message: 'Akun karyawan "' + nama + '" berhasil disimpan di database kantor.' };
  });
}

/**
 * Hapus Permanen Akun Karyawan dari DB_MASTER -> Staff_Users
 */
function deleteStaffPermanentMenu4GAS(token, staffId) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  if (!staffId || staffId === session.notarisId) throw new Error('ID Karyawan tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sStaff = masterSS.getSheetByName('Staff_Users');
    if (!sStaff) throw new Error('Sheet Staff_Users belum tersedia.');
    const rows = sStaff.getDataRange().getValues();

    let deletedInfo = null;
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(staffId)) {
        deletedInfo = { nama: String(rows[i][1]), username: String(rows[i][2]), email: String(rows[i][6] || '') };
        sStaff.deleteRow(i + 1);
        break;
      }
    }
    if (!deletedInfo) throw new Error('Akun karyawan tidak ditemukan.');
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    if (authDbId && typeof removeStaffRoutingByStaffId === 'function') {
      removeStaffRoutingByStaffId(SpreadsheetApp.openById(authDbId), staffId);
    }

    if (deletedInfo.email && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        deletedInfo.email,
        'Pemberitahuan Penghapusan Akun Staf — DN Smart',
        'PENGHAPUSAN AKUN STAF',
        'Akun Staf Anda Telah Dihapus Permanen',
        'Yth. <strong>' + deletedInfo.nama + '</strong>,<br/>Akun staf Anda pada kantor <strong>' + (session.namaNotarisPpat || session.namaNotaris) + '</strong> telah dihapus secara permanen oleh Owner Notaris.',
        [
          { label: 'Kode Kantor', value: session.notarisId },
          { label: 'Username', value: deletedInfo.username },
          { label: 'Status', value: 'Dihapus Permanen' }
        ]
      );
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, 'STAF', 'HAPUS PERMANEN STAF', 'Menghapus akun "' + deletedInfo.nama + '" (@' + deletedInfo.username + ').');
    }
    return { success: true, message: 'Akun karyawan "' + deletedInfo.nama + '" dihapus permanen.' };
  });
}

function ensurePicDefaultsSheetM4_(masterSS) {
  let sPic = masterSS.getSheetByName('Pic_Defaults');
  if (!sPic) {
    sPic = masterSS.insertSheet('Pic_Defaults');
    sPic.getRange(1, 1, 1, 6).setValues([[
      'default_id', 'category', 'scope_name', 'pic_staff_id', 'pic_name', 'updated_at'
    ]]);
    sPic.setFrozenRows(1);
  }
  return sPic;
}

function savePicDefaultMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  const category = String((payload && payload.category) || '').trim();
  const scopeName = String((payload && payload.scopeName) || '').trim();
  const picStaffId = String((payload && payload.picStaffId) || '').trim();
  const picName = String((payload && payload.picName) || '').trim();
  if (!scopeName || !picStaffId) throw new Error('Nama pekerjaan dan PIC wajib diisi.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sPic = ensurePicDefaultsSheetM4_(masterSS);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm');
    const rows = sPic.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1] || '').trim().toLowerCase() === category.toLowerCase() &&
          String(rows[i][2] || '').trim().toLowerCase() === scopeName.toLowerCase()) {
        foundRow = i + 1;
        break;
      }
    }
    if (foundRow > 0) {
      sPic.getRange(foundRow, 4, 1, 3).setValues([[picStaffId, picName, nowStr]]);
    } else {
      const defId = 'PIC-' + Date.now();
      sPic.appendRow([defId, category || 'Semua', scopeName, picStaffId, picName, nowStr]);
    }
    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, 'PIC_DEFAULT', 'MAPPING DEFAULT PIC', scopeName + ' (' + (category || 'Semua') + ') -> ' + picName);
    }
    return { success: true, message: 'Default PIC untuk "' + scopeName + '" berhasil disimpan.' };
  });
}

function deletePicDefaultMenu4GAS(token, defaultId) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  const id = String(defaultId || '').trim();
  if (!id) throw new Error('ID mapping tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sPic = ensurePicDefaultsSheetM4_(masterSS);
    const rows = sPic.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0] || '').trim() === id) {
        sPic.deleteRow(i + 1);
        return { success: true, message: 'Mapping default PIC dihapus.' };
      }
    }
    throw new Error('Mapping tidak ditemukan.');
  });
}

function saveRegisterSeedMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  const rType = String((payload && payload.regType) || 'PPAT').trim().toUpperCase();
  const aType = 'ALL';
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rPeriod = (typeof resolveRegisterPeriod_ === 'function')
    ? resolveRegisterPeriod_(rType, payload && payload.regPeriod, tz)
    : (rType === 'PPAT' ? Utilities.formatDate(new Date(), tz, 'yyyy') : (rType === 'NOTARIS' ? Utilities.formatDate(new Date(), tz, 'yyyy-MM') : 'ALL'));
  const lastNum = Math.max(0, Math.floor(Number((payload && payload.lastNumber) || 0)));

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const { sCfg } = ensureRegisterSheets_(masterSS);
    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
    const rows = sCfg.getDataRange().getValues();
    let found = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === rType &&
          String(rows[i][1] || '').trim().toUpperCase() === aType &&
          (typeof normalizePeriodCell_ === 'function' ? normalizePeriodCell_(rows[i][2], rType, tz) : String(rows[i][2] || '').trim()) === rPeriod) {
        found = i + 1;
        break;
      }
    }
    if (found > 0) {
      sCfg.getRange(found, 4, 1, 2).setValues([[lastNum, nowStr]]);
    } else {
      sCfg.appendRow([rType, aType, "'" + rPeriod, lastNum, nowStr]);
    }
    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, 'REGISTER', 'SET ANGKA AWAL REGISTER', rType + ' / ' + aType + ' (' + rPeriod + ') -> ' + lastNum);
    }
    return { success: true, message: 'Angka terakhir register ' + rType + ' - ' + aType + ' disimpan: ' + lastNum };
  });
}


function cascadeRenumberRegisterMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  const password = String((payload && payload.password) || '');
  if (!password) throw new Error('Password login Owner wajib diisi untuk konfirmasi Ganti Semua Urutan.');

  // Verifikasi password Owner terhadap Users_Notaris
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  const uSheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  const uRows = uSheet.getDataRange().getValues();
  const passHash = hashPassword(password);
  let verified = false;
  for (let i = 1; i < uRows.length; i++) {
    if (String(uRows[i][0] || '') === String(session.notarisId || '') ||
        String(uRows[i][2] || '').toLowerCase() === String(session.username || '').toLowerCase()) {
      if (String(uRows[i][3] || '') === passHash) {
        verified = true;
        break;
      }
    }
  }
  if (!verified) throw new Error('Password salah. Ganti Semua Urutan dibatalkan.');

  const rType = String((payload && payload.regType) || 'PPAT').trim().toUpperCase();
  const aType = 'ALL';
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const rPeriod = (typeof resolveRegisterPeriod_ === 'function')
    ? resolveRegisterPeriod_(rType, payload && payload.regPeriod, tz)
    : (rType === 'PPAT' ? Utilities.formatDate(new Date(), tz, 'yyyy') : (rType === 'NOTARIS' ? Utilities.formatDate(new Date(), tz, 'yyyy-MM') : 'ALL'));
  const startNum = Math.max(1, Math.floor(Number((payload && payload.startNumber) || 1)));

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const { sCfg } = ensureRegisterSheets_(masterSS);
    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    // Update urutan nomor pada Order_Scopes yang cocok (kolom 16 / index 15)
    let updatedCount = 0;
    let nextNum = startNum;
    const sScopes = detailSS.getSheetByName('Order_Scopes');
    if (sScopes && sScopes.getLastRow() > 1 && sScopes.getLastColumn() >= 17) {
      const scRows = sScopes.getRange(1, 1, sScopes.getLastRow(), Math.max(17, sScopes.getLastColumn())).getValues();
      for (let i = 1; i < scRows.length; i++) {
        const rowType = String(scRows[i][12] || '').trim().toUpperCase();
        const rowPeriod = (typeof normalizePeriodCell_ === 'function' ? normalizePeriodCell_(scRows[i][16], rowType, tz) : String(scRows[i][16] || '').trim());
        if (rType === 'REPERTORIUM_PPAT' || rType === 'REPERTORIUM_NOTARIS') {
          const wantType = rType === 'REPERTORIUM_PPAT' ? 'PPAT' : 'NOTARIS';
          if (rowType === wantType && String(scRows[i][17] || '') !== '') {
            sScopes.getRange(i + 1, 18).setValue(nextNum);
            nextNum++;
            updatedCount++;
          }
        } else if (rType === 'REPERTORIUM') {
          if (rowType !== 'PERIZINAN' && rowType !== '' && String(scRows[i][17] || '') !== '') {
            sScopes.getRange(i + 1, 18).setValue(nextNum);
            nextNum++;
            updatedCount++;
          }
        } else {
          const periodMatch = rType === 'PPAT' ? (rowPeriod.slice(0, 4) === rPeriod) : (rowPeriod === rPeriod);
          if (rowType === rType && periodMatch && String(scRows[i][15] || '') !== '') {
            sScopes.getRange(i + 1, 16).setValue(nextNum);
            nextNum++;
            updatedCount++;
          }
        }
      }
    }

    const newLastNumber = updatedCount > 0 ? (nextNum - 1) : (startNum - 1);
    const cfgRows = sCfg.getDataRange().getValues();
    let oldLastNumber = 0;
    let foundCfg = -1;
    for (let i = 1; i < cfgRows.length; i++) {
      if (String(cfgRows[i][0] || '').trim().toUpperCase() === rType &&
          String(cfgRows[i][1] || '').trim().toUpperCase() === aType &&
          (typeof normalizePeriodCell_ === 'function' ? normalizePeriodCell_(cfgRows[i][2], rType, tz) : String(cfgRows[i][2] || '').trim()) === rPeriod) {
        foundCfg = i + 1;
        oldLastNumber = Number(cfgRows[i][3] || 0);
        break;
      }
    }
    if (foundCfg > 0) {
      sCfg.getRange(foundCfg, 4, 1, 2).setValues([[newLastNumber, nowStr]]);
    } else {
      sCfg.appendRow([rType, aType, "'" + rPeriod, newLastNumber, nowStr]);
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(
        session,
        'REGISTER',
        'GANTI SEMUA URUTAN REGISTER',
        rType + ' / ' + aType + ' (' + rPeriod + ') diurutkan ulang mulai #' + startNum +
        ' (' + updatedCount + ' item diperbarui, counter akhir #' + oldLastNumber + ' -> #' + newLastNumber + ') — terverifikasi password.'
      );
    }
    return {
      success: true,
      updatedCount: updatedCount,
      lastNumber: newLastNumber,
      message: 'Berhasil mengganti ' + updatedCount + ' urutan nomor register ' + rType + ' - ' + aType + ' (' + rPeriod + ') mulai dari #' + startNum + '.'
    };
  });
}


function resetAllRegistersMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  const password = String((payload && payload.password) || '');
  if (!password) throw new Error('Password login Owner wajib diisi untuk konfirmasi Reset Semua Register.');

  // Verifikasi password Owner
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  const uSheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  const uRows = uSheet.getDataRange().getValues();
  const passHash = hashPassword(password);
  let verified = false;
  for (let i = 1; i < uRows.length; i++) {
    if (String(uRows[i][0] || '') === String(session.notarisId || '') ||
        String(uRows[i][2] || '').toLowerCase() === String(session.username || '').toLowerCase()) {
      if (String(uRows[i][3] || '') === passHash) {
        verified = true;
        break;
      }
    }
  }
  if (!verified) throw new Error('Password salah. Reset Semua Register dibatalkan.');

  const clearOrderScopesNums = Boolean(payload && payload.clearOrderNumbers);

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const { sCfg, sVoid } = ensureRegisterSheets_(masterSS);
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const curYear = Utilities.formatDate(new Date(), tz, 'yyyy');
    const curMonth = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    // Bersihkan Register_Config lama lalu isi ulang tepat 4 buku paten mulai dari 0
    sCfg.clearContents();
    sCfg.getRange(1, 1, 5, 5).setValues([
      ['reg_type', 'akta_type', 'reg_period', 'last_number', 'updated_at'],
      ['PPAT', 'ALL', curYear, 0, nowStr],
      ['NOTARIS', 'ALL', "'" + curMonth, 0, nowStr],
      ['REPERTORIUM_PPAT', 'ALL', 'ALL', 0, nowStr],
      ['REPERTORIUM_NOTARIS', 'ALL', 'ALL', 0, nowStr]
    ]);
    sCfg.getRange(2, 3, Math.max(1, sCfg.getLastRow() - 1), 1).setNumberFormat('@');
    sCfg.setFrozenRows(1);

    // Bersihkan antrean nomor batal lama
    sVoid.clearContents();
    sVoid.getRange(1, 1, 1, 8).setValues([[
      'void_id', 'reg_type', 'akta_type', 'reg_period', 'reg_number', 'deleted_order_id', 'status', 'created_at'
    ]]);
    sVoid.setFrozenRows(1);

    let clearedScopes = 0;
    if (clearOrderScopesNums) {
      const sScopes = detailSS.getSheetByName('Order_Scopes');
      if (sScopes && sScopes.getLastRow() > 1 && sScopes.getLastColumn() >= 16) {
        const lastRow = sScopes.getLastRow();
        const colsToClear = sScopes.getLastColumn() >= 18 ? 3 : 2;
        const blanks = [];
        for (let r = 0; r < lastRow - 1; r++) blanks.push(new Array(colsToClear).fill(''));
        sScopes.getRange(2, 16, lastRow - 1, colsToClear).setValues(blanks);
        clearedScopes = lastRow - 1;
      }
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(
        session,
        'REGISTER',
        'RESET SEMUA REGISTER',
        'Seluruh counter register lama dihapus dan di-reset ke 4 buku paten (mulai 0)' +
        (clearOrderScopesNums ? (' • ' + clearedScopes + ' baris nomor pada Order_Scopes ikut dikosongkan.') : '.')
      );
    }

    return {
      success: true,
      message: 'Semua register lama berhasil di-reset ke 4 buku paten (mulai dari 0).' +
        (clearOrderScopesNums ? (' Nomor register lama pada ' + clearedScopes + ' item order ikut dibersihkan.') : '')
    };
  });
}
