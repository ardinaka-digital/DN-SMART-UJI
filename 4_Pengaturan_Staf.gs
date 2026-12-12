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
  const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(sheet);
  const rows = sheet.getDataRange().getValues();

  let office = null;
  const staffList = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) === session.notarisId) {
      office = {
        notarisId: String(r[0]),
        namaNotaris: String(r[1]),
        namaNotarisPpat: String(r[16] || r[1] || ''),
        alamatKantor: String(r[19] || ''),
        emailNotaris: String(r[20] || ''),
        noWa: String(r[21] || ''),
        hasLogo: Boolean(r[17])
      };
    } else if (String(r[5]) === session.notarisId) {
      let parsedPerms = null;
      if (r[18]) { try { parsedPerms = JSON.parse(String(r[18])); } catch (e) {} }
      const perms = typeof normalizePermissions === 'function' ? normalizePermissions(parsedPerms, false) : (parsedPerms || getDefaultStaffPermissions());
      staffList.push({
        staffId: String(r[0]),
        nama: String(r[1]),
        username: String(r[2]),
        role: String(r[4]),
        status: String(r[12]),
        email: String(r[20] || ''),
        noWa: String(r[21] || ''),
        createdAt: String(r[15] || ''),
        permissions: perms
      });
    }
  }

  return { office: office, staffList: staffList };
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
    return {
      success: true,
      logoDataUrl: newLogoDataUrl,
      office: { namaNotaris: namaNotaris, namaNotarisPpat: namaPpat, alamatKantor: alamat, emailNotaris: emailNotaris, noWa: noWa },
      message: 'Profil kantor & logo berhasil diperbarui (+ notifikasi email terkirim).'
    };
  });
}

/**
 * Tambah atau Edit Akun Karyawan + Matriks Izin RBAC + Kirim Email Konfirmasi
 */
function saveStaffAccountMenu4GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(sheet);
    const rows = sheet.getDataRange().getValues();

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

    let targetRowIdx = -1;
    let ownerRow = null;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === session.notarisId) ownerRow = rows[i];
      if (isEdit && String(rows[i][0]) === String(payload.staffId) && String(rows[i][5]) === session.notarisId) {
        targetRowIdx = i + 1;
      }
      if (String(rows[i][2]).trim().toLowerCase() === username) {
        if (!isEdit || String(rows[i][0]) !== String(payload.staffId)) {
          throw new Error('Username "' + username + '" sudah dipakai akun lain.');
        }
      }
    }
    if (!ownerRow) throw new Error('Data induk Owner tidak ditemukan.');

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const permsStr = JSON.stringify(perms);

    if (isEdit) {
      if (targetRowIdx === -1) throw new Error('Akun karyawan tidak ditemukan.');
      sheet.getRange(targetRowIdx, 2).setValue(nama);
      sheet.getRange(targetRowIdx, 3).setValue(username);
      if (password && password.length >= 6) {
        sheet.getRange(targetRowIdx, 4).setValue(hashPassword(password));
      }
      sheet.getRange(targetRowIdx, 13).setValue(status);
      sheet.getRange(targetRowIdx, 19).setValue(permsStr);
      sheet.getRange(targetRowIdx, 21).setValue(email);
      sheet.getRange(targetRowIdx, 22).setNumberFormat('@');
      sheet.getRange(targetRowIdx, 22).setValue(noWa);
    } else {
      const staffId = 'STF-' + Math.floor(1000 + Math.random() * 9000);
      const newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 22).setNumberFormat('@');
      sheet.getRange(newRow, 1, 1, 22).setValues([[
        staffId, nama, username, hashPassword(password), 'Staf / Karyawan',
        session.notarisId, String(ownerRow[6]), String(ownerRow[7]), String(ownerRow[8]),
        String(ownerRow[9]), String(ownerRow[10]), String(ownerRow[11]), status,
        String(ownerRow[13]), Number(ownerRow[14]) || 1024, nowStr,
        String(ownerRow[16] || ''), String(ownerRow[17] || ''), permsStr,
        String(ownerRow[19] || ''), email, noWa
      ]]);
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

    return { success: true, message: 'Akun karyawan "' + nama + '" berhasil disimpan.' };
  });
}

/**
 * Hapus Permanen Akun Karyawan dari Users_Notaris
 */
function deleteStaffPermanentMenu4GAS(token, staffId) {
  const session = getSessionFromToken(token);
  assertOwnerSession(session);
  if (!staffId || staffId === session.notarisId) throw new Error('ID Karyawan tidak valid.');

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = sheet.getDataRange().getValues();

    let deletedInfo = null;
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(staffId) && String(rows[i][5]) === session.notarisId) {
        deletedInfo = { nama: String(rows[i][1]), username: String(rows[i][2]), email: String(rows[i][20] || '') };
        sheet.deleteRow(i + 1);
        break;
      }
    }
    if (!deletedInfo) throw new Error('Akun karyawan tidak ditemukan.');

    if (deletedInfo.email && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        deletedInfo.email,
        'Pemberitahuan Penghapusan Akun Staf — DN Smart',
        'PENGHAPUSAN AKUN STAF',
        'Akun Staf Anda Telah Dihapus Permanen',
        'Yth. <strong>' + deletedInfo.nama + '</strong>,<br/>Akun staf Anda pada kantor <strong>' + (session.namaNotarisPpat || session.namaNotaris) + '</strong> telah dihapus secara permanen oleh Owner Notaris.',
        [
          { label: 'Username', value: deletedInfo.username },
          { label: 'Status', value: 'Dihapus Permanen' }
        ]
      );
    }

    return { success: true, message: 'Akun karyawan "' + deletedInfo.nama + '" dihapus permanen.' };
  });
}
