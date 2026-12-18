// =====================================================================
// FILE: 9_Developer.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE: 9_Developer.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE 3 (TAHAP 1 - UPGRADE A+) : 9_Developer.gs
// FUNGSI                        : Kontrol Masa Aktif, Pantau Memori Drive,
//                                 Notifikasi Email Perubahan Akun, & Dummy
// =====================================================================

/**
 * Mengambil ringkasan seluruh akun Notaris, sisa masa aktif, kontak, & pemakaian memori
 */
function getDeveloperDashboard(token, forceRefresh) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }

  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(sheet);
  const rows = sheet.getDataRange().getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const staffByParent = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) && String(r[0]) !== String(r[5])) {
      const pId = String(r[5]);
      if (!staffByParent[pId]) staffByParent[pId] = [];
      staffByParent[pId].push({
        staffId: String(r[0]),
        nama: String(r[1]),
        username: String(r[2]),
        status: String(r[12]),
        email: String(r[20] || '')
      });
    }
  }

  const tenants = [];
  let totalUsedBytesAll = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) !== String(r[5])) continue;

    const cache = CacheService.getScriptCache();
    const folderIdStr = String(r[6] || '');
    const cacheKeyBytes = 'DEV_BYTES_' + folderIdStr;
    let usedBytes = 0;
    const cachedBytes = !forceRefresh && folderIdStr ? cache.get(cacheKeyBytes) : null;
    if (cachedBytes !== null && cachedBytes !== undefined) {
      usedBytes = Number(cachedBytes) || 0;
    } else if (folderIdStr) {
      try {
        const folder = DriveApp.getFolderById(folderIdStr);
        usedBytes = hitungUkuranFolderBytes(folder);
        try { cache.put(cacheKeyBytes, String(usedBytes), 600); } catch (ce) {}
      } catch (e) {
        usedBytes = 0;
      }
    }
    totalUsedBytesAll += usedBytes;

    const tz = Session.getScriptTimeZone();
    const expStr = (r[13] instanceof Date)
      ? Utilities.formatDate(r[13], tz, 'yyyy-MM-dd')
      : String(r[13] || '').trim().slice(0, 10);
    let diffDays = 0;
    if (/^\d{4}-\d{2}-\d{2}$/.test(expStr)) {
      const expDate = new Date(expStr + 'T00:00:00');
      const calc = Math.ceil((expDate - today) / (1000 * 60 * 60 * 24));
      diffDays = isNaN(calc) ? 0 : calc;
    }
    const quotaLimitMb = Number(r[14]) || 1024;
    const usedMb = Number((usedBytes / (1024 * 1024)).toFixed(2));

    tenants.push({
      notarisId: String(r[0]),
      namaNotaris: String(r[1]),
      namaNotarisPpat: String(r[16] || r[1] || ''),
      hasLogo: Boolean(r[17]),
      alamatKantor: String(r[19] || '-'),
      emailNotaris: String(r[20] || '-'),
      noWa: String(r[21] || '-'),
      username: String(r[2]),
      status: String(r[12]),
      expiredAt: expStr,
      email: String(r[20] || ''),
      sisaHari: diffDays,
      usedBytes: usedBytes,
      usedMb: usedMb,
      usedLabel: formatUkuranMemori(usedBytes),
      quotaLimitMb: quotaLimitMb,
      quotaLabel: quotaLimitMb >= 1024 ? (quotaLimitMb / 1024).toFixed(2) + ' GB' : quotaLimitMb + ' MB',
      usagePct: quotaLimitMb > 0 ? Math.min(100, Math.round((usedMb / quotaLimitMb) * 100)) : 0,
      incompleteFields: (function() {
        const miss = [];
        if (!String(r[20] || '').trim()) miss.push('Email');
        if (!String(r[19] || '').trim()) miss.push('Alamat');
        if (!String(r[21] || '').trim()) miss.push('No. WA');
        if (!String(r[17] || '').trim()) miss.push('Logo');
        return miss;
      })(),
      staffList: (function() {
        const nId = String(r[0]);
        const list = (staffByParent[nId] || []).slice();
        const cacheKeySt = 'DEV_STAFF_' + nId;
        const cachedSt = !forceRefresh ? cache.get(cacheKeySt) : null;
        if (cachedSt) {
          try { return list.concat(JSON.parse(cachedSt)); } catch (e) {}
        }
        const extra = [];
        try {
          if (r[7]) {
            const mSS = SpreadsheetApp.openById(String(r[7]));
            const sSt = mSS.getSheetByName('Staff_Users');
            if (sSt && sSt.getLastRow() > 1) {
              const sRows = sSt.getRange(2, 1, sSt.getLastRow() - 1, 8).getValues();
              sRows.forEach(sr => {
                extra.push({
                  staffId: String(sr[0]),
                  nama: String(sr[1]),
                  username: String(sr[2]),
                  status: String(sr[5] || 'AKTIF'),
                  email: String(sr[6] || '')
                });
              });
            }
          }
          try { cache.put(cacheKeySt, JSON.stringify(extra), 600); } catch (ce) {}
        } catch (e) {}
        return list.concat(extra);
      })()
    });
  }

  const authSSMain = SpreadsheetApp.openById(authDbId);
  const maintSheets = typeof ensureMaintenanceSheetsGAS_ === 'function' ? ensureMaintenanceSheetsGAS_(authSSMain) : null;
  const maintenanceRequests = [];
  const notificationAcks = [];

  if (maintSheets) {
    const reqRows = maintSheets.sReq.getDataRange().getValues();
    for (let i = reqRows.length - 1; i >= 1; i--) {
      const rr = reqRows[i];
      if (!rr[0]) continue;
      maintenanceRequests.push({
        reqId: String(rr[0]),
        notarisId: String(rr[1]),
        namaKantor: String(rr[2]),
        requester: String(rr[3]),
        paketLabel: String(rr[4]),
        months: Number(rr[5]) || 1,
        nominal: Number(rr[6]) || 0,
        bankTujuan: String(rr[7]),
        catatan: String(rr[8] || ''),
        buktiUrl: String(rr[10] || ''),
        status: String(rr[11] || 'PENDING'),
        createdAt: String(rr[12] || ''),
        processedAt: String(rr[13] || ''),
        devNote: String(rr[14] || '')
      });
      if (maintenanceRequests.length >= 60) break;
    }

    const ackRows = maintSheets.sAck.getDataRange().getValues();
    for (let i = ackRows.length - 1; i >= 1; i--) {
      const ar = ackRows[i];
      if (!ar[0]) continue;
      notificationAcks.push({
        ackId: String(ar[0]),
        notarisId: String(ar[1]),
        namaKantor: String(ar[2]),
        username: String(ar[3]),
        namaUser: String(ar[4]),
        role: String(ar[5]),
        notifType: String(ar[6]),
        detail: String(ar[7] || ''),
        ackedAt: String(ar[8] || '')
      });
      if (notificationAcks.length >= 100) break;
    }
  }

  return {
    totalTenants: Number(tenants.length) || 0,
    totalUsedLabel: String(formatUkuranMemori(totalUsedBytesAll) || '0 B'),
    devUsername: String(getScriptProp('DN_SMART_DEV_USER') || session.username || ''),
    devEmail: String(getScriptProp('DN_SMART_DEV_EMAIL') || 'ardinaka.digital@gmail.com'),
    tenants: tenants,
    maintenanceConfig: typeof getMaintenancePublicConfigGAS === 'function' ? getMaintenancePublicConfigGAS() : {},
    maintenanceRequests: maintenanceRequests,
    notificationAcks: notificationAcks,
    emailLogs: (function() {
      const list = [];
      if (maintSheets && maintSheets.sEmail) {
        const eRows = maintSheets.sEmail.getDataRange().getValues();
        for (let i = eRows.length - 1; i >= 1; i--) {
          const er = eRows[i];
          if (!er[0]) continue;
          list.push({
            logId: String(er[0]),
            sentAt: String(er[1] || ''),
            toEmail: String(er[2] || ''),
            subject: String(er[3] || ''),
            badgeType: String(er[4] || ''),
            status: String(er[5] || ''),
            errorMsg: String(er[6] || ''),
            attachmentName: String(er[7] || ''),
            attachmentFileId: String(er[8] || ''),
            attachmentUrl: String(er[9] || '')
          });
          if (list.length >= 150) break;
        }
      }
      return list;
    })()
  };
}

/**
 * Mengatur masa aktif, kuota, & status Notaris + Otomatis kirim Email Konfirmasi Perubahan
 */
function updateNotarisControl(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = sheet.getDataRange().getValues();

    const targetId = String(payload.notarisId || '');
    const newExpiredAt = String(payload.expiredAt || '').slice(0, 10);
    const newQuotaMb = Math.max(50, Number(payload.quotaLimitMb) || 1024);
    const newStatus = payload.status === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';

    let updatedCount = 0;
    let ownerInfo = null;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][5]) === targetId || String(rows[i][0]) === targetId) {
        sheet.getRange(i + 1, 13).setValue(newStatus);
        sheet.getRange(i + 1, 14).setValue(newExpiredAt);
        sheet.getRange(i + 1, 15).setValue(newQuotaMb);
        updatedCount++;
        if (String(rows[i][0]) === String(rows[i][5])) {
          ownerInfo = {
            namaPpat: String(rows[i][16] || rows[i][1] || ''),
            email: String(rows[i][20] || '')
          };
        }
      }
    }

    if (updatedCount === 0) throw new Error('ID Notaris tidak ditemukan.');

    if (ownerInfo && ownerInfo.email && typeof sendNotarisNotificationEmail === 'function') {
      const quotaLabel = newQuotaMb >= 1024 ? (newQuotaMb / 1024).toFixed(2) + ' GB' : newQuotaMb + ' MB';
      sendNotarisNotificationEmail(
        ownerInfo.email,
        'Konfirmasi Pembaruan Status & Kuota Akun DN Smart (' + targetId + ')',
        'PEMBARUAN STATUS & KUOTA AKUN',
        'Konfirmasi Perubahan Akun Kantor Anda',
        'Yth. <strong>' + ownerInfo.namaPpat + '</strong>,<br/>Pengaturan lisensi, masa aktif, atau kapasitas penyimpanan cloud kantor Anda pada <strong>DN Smart</strong> baru saja diperbarui oleh Developer:',
        [
          { label: 'ID Kantor Notaris', value: targetId },
          { label: 'Status Akun', value: newStatus },
          { label: 'Masa Aktif Berakhir', value: newExpiredAt },
          { label: 'Batas Kuota Drive', value: quotaLabel }
        ],
        'Perubahan ini berlaku langsung untuk akun Owner beserta seluruh akun staf di kantor Anda.'
      );
    }

    return { success: true, message: 'Kontrol masa aktif & kuota diperbarui (+ notifikasi email terkirim).' };
  });
}

/**
 * GENERATOR PAKET DUMMY NOTARIS LENGKAP (Hanya Developer)
 */
function createDummyNotarisPackageGAS(token) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }

  const suffix = Math.floor(100 + Math.random() * 900);
  const ownerUsername = 'demo.notaris' + suffix;
  const ownerPass = 'demo1234';
  const staffUsername = 'staf.demo' + suffix;
  const staffPass = 'staf1234';

  const regRes = registerNotaris({
    namaNotaris: 'Kantor Notaris Demo ' + suffix,
    namaNotarisPpat: 'Dr. Demo Nusantara, S.H., M.Kn. — Notaris & PPAT',
    alamatKantor: 'Jl. Engku Putri No. ' + suffix + ', Batam Kota',
    emailNotaris: 'demo' + suffix + '@dnsmart.local',
    noWa: '08123456' + suffix,
    username: ownerUsername,
    password: ownerPass,
    skipEmail: true,
    skipContactValidation: true
  });

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const authSheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = authSheet.getDataRange().getValues();
    let ownerRow = null;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === regRes.notarisId) { ownerRow = rows[i]; break; }
    }
    if (!ownerRow) throw new Error('Gagal membaca akun dummy yang baru dibuat.');

    const notarisId = String(ownerRow[0]);
    const masterSS = SpreadsheetApp.openById(String(ownerRow[7]));
    const detailSS = SpreadsheetApp.openById(String(ownerRow[8]));
    const logsSS = SpreadsheetApp.openById(String(ownerRow[9]));
    const berkasRoot = DriveApp.getFolderById(String(ownerRow[10]));

    if (typeof setupSheetMenu1 === 'function') setupSheetMenu1(masterSS, detailSS);
    if (typeof setupSheetMenu2 === 'function') setupSheetMenu2(detailSS, logsSS);
    if (typeof setupSheetMenu3 === 'function') setupSheetMenu3(detailSS);

    const staffId = 'STF-' + Math.floor(1000 + Math.random() * 9000);
    const staffPerms = {
      isOwner: false,
      menus: { menu1: true, menu2: true, menu3: true, menu4: false },
      actions: { canView: true, canEdit: true, canDeletePermanent: false, canPrintPdf: true }
    };
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const sStaffDemo = typeof ensureStaffUsersSheet === 'function'
      ? ensureStaffUsersSheet(masterSS)
      : masterSS.getSheetByName('Staff_Users');
    if (sStaffDemo) {
      const sRowIdx = sStaffDemo.getLastRow() + 1;
      sStaffDemo.getRange(sRowIdx, 8).setNumberFormat('@');
      sStaffDemo.getRange(sRowIdx, 1, 1, 10).setValues([[
        staffId, 'Staf Admin Demo ' + suffix, staffUsername, hashPassword(staffPass), 'Staf / Karyawan',
        'AKTIF', 'staf' + suffix + '@dnsmart.local', '08199887' + suffix, nowStr, JSON.stringify(staffPerms)
      ]]);
      if (typeof upsertStaffRouting === 'function') {
        upsertStaffRouting(SpreadsheetApp.openById(authDbId), staffUsername, notarisId, String(ownerRow[7]), staffId);
      }
    }

    const sPending = masterSS.getSheetByName('Pending_Orders');
    const pndPayload = {
      konsumen: 'Bpk. Hendra Wijaya (Draft)',
      kategoriTipe: 'Bank',
      bankNama: 'Bank Mandiri',
      bankCabang: 'KC Batam Centre',
      bankKacab: 'Ibu Sari',
      kategoriNama: 'Bank Mandiri - KC Batam Centre',
      jenisAkta: 'AJB & APHT',
      tglAkad: '2026-12-20',
      noShgb: 'SHGB No. 08812',
      selectedScopes: [{ category: 'BPN', name: 'Cek Sertifikat', cost: 250000 }],
      akadBroughtDocs: ['Sertifikat Asli', 'PBB']
    };
    sPending.appendRow(['PND-DEMO1', pndPayload.konsumen, pndPayload.kategoriNama, JSON.stringify(pndPayload), '', nowStr]);

    const yearFolder = berkasRoot.createFolder(String(new Date().getFullYear()));
    const sOrders = masterSS.getSheetByName('Orders');
    const sScopes = detailSS.getSheetByName('Order_Scopes');
    const sDocsNotary = detailSS.getSheetByName('Order_Docs_Notary');
    const sAkad = detailSS.getSheetByName('Order_Akad_Docs');
    const sSteps = detailSS.getSheetByName('Notary_Steps');
    const sLogs = logsSS.getSheetByName('Activity_Logs');

    const dummyOrders = [
      { id: 'ORD-DEMO1', konsumen: 'Ibu Siti Rahmawati', tipe: 'Bank', bank: 'Bank BTN', cab: 'KC Nagoya', kacab: 'Bpk. Andi', mitra: 'Bank BTN - KC Nagoya', akta: 'AJB & APHT', tglAkad: '2026-12-01', shgb: 'SHGB No. 01234', tglSelesai: '2027-03-01', inBox: false, box: '' },
      { id: 'ORD-DEMO2', konsumen: 'PT Batam Karya Properti', tipe: 'Developer', bank: '', cab: '', kacab: '', mitra: 'PT Batam Karya Properti', akta: 'PPJB', tglAkad: '2026-11-20', shgb: 'SHGB No. 05567', tglSelesai: '2027-02-20', inBox: false, box: '' },
      { id: 'ORD-DEMO3', konsumen: 'Bpk. Budi Santoso', tipe: 'PT', bank: '', cab: '', kacab: '', mitra: 'PT Maju Jaya', akta: 'Roya & Balik Nama', tglAkad: '2026-11-05', shgb: 'SHM No. 00911', tglSelesai: '2027-02-05', inBox: true, box: 'BOX-2026-001' }
    ];

    dummyOrders.forEach((o, idx) => {
      const f = yearFolder.createFolder(o.id + ' - ' + o.konsumen);
      sOrders.appendRow([o.id, o.konsumen, o.tipe, o.bank, o.cab, o.kacab, o.mitra, o.akta, o.tglAkad, 'AKD-0' + (idx + 1), o.shgb, o.tglSelesai, o.tglAkad, 'No. 1' + idx, o.inBox, o.box, f.getId(), '2026-12-01', nowStr]);
      sScopes.appendRow(['SC-D1-' + idx, o.id, 'Akta', 'Pembuatan Akta ' + o.akta, 3500000, idx === 2 ? 'selesai' : 'proses', idx !== 1, idx !== 1 ? '2026-12-05' : '', idx === 0 ? 'Menunggu tanda tangan para pihak' : '']);
      sScopes.appendRow(['SC-D2-' + idx, o.id, 'BPN', 'Balik Nama / HT di BPN', 2500000, idx === 1 ? 'kendala' : (idx === 2 ? 'selesai' : 'belum'), idx === 2, idx === 2 ? '2026-12-08' : '', idx === 1 ? 'Kurang bukti lunas PBB tahun berjalan' : '']);
      sDocsNotary.appendRow(['DN-D-' + idx, o.id, 'Sertifikat Asli ' + o.shgb, 'Berkas Fisik', '', 'asli_notaris']);
      sAkad.appendRow(['AD-D-' + idx, o.id, 'Cover Note Bank', idx === 2 ? 'selesai' : 'di_mitra', '2026-12-05', idx === 2 ? 'Sudah arsip' : 'Masih dipegang analis bank']);
      sSteps.appendRow(['ST-D1-' + idx, o.id, 1, 'Cek Kesesuaian Sertifikat di BPN', true]);
      sSteps.appendRow(['ST-D2-' + idx, o.id, 2, 'Penomoran & Penjilidan Minuta', idx === 2]);
      sLogs.appendRow(['LOG-D-' + idx, o.id, nowStr, 'Developer Generator', 'Paket Dummy Dibuat', 'Data contoh siap diuji pada Menu 1, 2, & 3.']);
    });

    return {
      success: true,
      credentials: {
        notarisId: notarisId,
        ownerUser: ownerUsername,
        ownerPass: ownerPass,
        staffUser: staffUsername,
        staffPass: staffPass
      },
      message: 'Paket Dummy Notaris Lengkap berhasil dibuat!'
    };
  });
}

/**
 * Helper pengecekan kuota sebelum upload file (dipanggil dari 1_Input_Order.gs)
 */
function cekKuotaNotarisAman(session, tambahanBytes) {
  if (!session || !session.rootFolderId) return true;
  const folder = DriveApp.getFolderById(session.rootFolderId);
  const usedBytes = hitungUkuranFolderBytes(folder);
  const limitBytes = (Number(session.quotaLimitMb) || 1024) * 1024 * 1024;
  if (usedBytes + tambahanBytes > limitBytes) {
    throw new Error(
      'Kuota penyimpanan Anda sudah penuh (' + formatUkuranMemori(usedBytes) +
      ' / ' + session.quotaLimitMb + ' MB). Hubungi Developer untuk menambah kapasitas.'
    );
  }
  return true;
}

/**
 * Update Password Akun Developer + Opsi Kirim Notifikasi ke Email
 */
function updateDeveloperPasswordGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }

  const oldPassword = String(payload.oldPassword || '');
  const newUsername = String(payload.newUsername || '').trim().toLowerCase();
  const newPassword = String(payload.newPassword || '');
  const devEmail = String(payload.email || '').trim();
  const extraEmails = String(payload.extraEmails || '').trim();
  const sendEmail = Boolean(payload.sendEmail);

  if (!oldPassword) throw new Error('Kata sandi lama Developer wajib diisi.');
  if (newPassword && newPassword.length < 6) throw new Error('Kata sandi baru minimal 6 karakter.');

  const currentHash = getScriptProp('DN_SMART_DEV_PASS_HASH') || '';
  if (hashPassword(oldPassword) !== currentHash) {
    throw new Error('Kata sandi lama Developer tidak sesuai.');
  }

  const finalUser = newUsername || String(getScriptProp('DN_SMART_DEV_USER') || session.username);
  if (newUsername) setScriptProp('DN_SMART_DEV_USER', finalUser);
  if (newPassword) setScriptProp('DN_SMART_DEV_PASS_HASH', hashPassword(newPassword));
  if (devEmail) setScriptProp('DN_SMART_DEV_EMAIL', devEmail);

  session.username = finalUser;
  CacheService.getScriptCache().put('SESI_' + token, JSON.stringify(session), 21600);

  let emailSent = false;
  const recipients = [devEmail || getScriptProp('DN_SMART_DEV_EMAIL') || 'ardinaka.digital@gmail.com']
    .concat(extraEmails.split(/[,;\s]+/))
    .map(x => String(x || '').trim())
    .filter((x, idx, arr) => x && x.indexOf('@') > 0 && arr.indexOf(x) === idx);

  if (sendEmail && recipients.length && typeof sendNotarisNotificationEmail === 'function') {
    recipients.forEach(rcp => {
      sendNotarisNotificationEmail(
        rcp,
        'Konfirmasi Update Akun & Password Developer — DN Smart (Ardinaka Digital)',
        'KEAMANAN AKUN DEVELOPER',
        'Akun Developer DN Smart Diperbarui',
        'Halo <strong>Ardinaka Digital / Developer</strong>,<br/>Informasi akun akses panel kontrol <strong>DN Smart</strong> baru saja diperbarui:',
        [
          { label: 'Username Developer', value: finalUser },
          { label: 'Kata Sandi Baru', value: newPassword ? newPassword : '(Tetap menggunakan sandi lama)' },
          { label: 'Email Utama Developer', value: devEmail || getScriptProp('DN_SMART_DEV_EMAIL') || '-' },
          { label: 'Waktu Perubahan', value: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm') }
        ]
      );
    });
    emailSent = true;
  }

  return {
    success: true,
    devUsername: finalUser,
    devEmail: devEmail || getScriptProp('DN_SMART_DEV_EMAIL') || 'ardinaka.digital@gmail.com',
    emailSent: emailSent,
    message: emailSent
      ? 'Akun Developer diperbarui & notifikasi terkirim ke: ' + recipients.join(', ')
      : 'Akun Developer berhasil diperbarui.'
  };
}

function permanentDeleteDriveItemGAS_(itemId) {
  if (!itemId) return { permanent: true };
  try {
    if (typeof Drive !== 'undefined' && Drive.Files) {
      if (typeof Drive.Files.remove === 'function') {
        Drive.Files.remove(String(itemId));
        return { permanent: true };
      }
      if (typeof Drive.Files.delete === 'function') {
        Drive.Files.delete(String(itemId));
        return { permanent: true };
      }
    }
  } catch (e) {}

  try {
    DriveApp.getFolderById(String(itemId)).setTrashed(true);
    return { permanent: false };
  } catch (e1) {
    try {
      DriveApp.getFileById(String(itemId)).setTrashed(true);
      return { permanent: false };
    } catch (e2) {
      return { permanent: false };
    }
  }
}

/**
 * Hapus FULL PERMANEN Akun Notaris (+ Karyawan & Drive) atau Akun Karyawan dengan Sandi 847847
 */
function permanentDeleteAccountByDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }
  if (String(payload.securityPin || '').trim() !== '847847') {
    throw new Error('Sandi keamanan salah! Masukkan kode 847847 untuk menghapus permanen.');
  }

  const targetType = String(payload.targetType || '').toUpperCase();
  const targetId = String(payload.targetId || '').trim();
  if (!targetId) throw new Error('ID akun tidak valid.');

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = sheet.getDataRange().getValues();

    if (targetType === 'STAFF') {
      let deletedName = '';
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === targetId && String(rows[i][0]) !== String(rows[i][5])) {
          deletedName = String(rows[i][1]);
          sheet.deleteRow(i + 1);
          break;
        }
      }
      const authSSDel = SpreadsheetApp.openById(authDbId);
      const sRouteDel = authSSDel.getSheetByName('Staff_Routing');
      if (sRouteDel && sRouteDel.getLastRow() > 1) {
        const rRowsDel = sRouteDel.getDataRange().getValues();
        for (let r = rRowsDel.length - 1; r >= 1; r--) {
          if (String(rRowsDel[r][3]) === targetId) {
            const dbMId = String(rRowsDel[r][2] || '');
            sRouteDel.deleteRow(r + 1);
            if (dbMId) {
              try {
                const sStDel = SpreadsheetApp.openById(dbMId).getSheetByName('Staff_Users');
                if (sStDel && sStDel.getLastRow() > 1) {
                  const stRows = sStDel.getDataRange().getValues();
                  for (let k = stRows.length - 1; k >= 1; k--) {
                    if (String(stRows[k][0]) === targetId) {
                      if (!deletedName) deletedName = String(stRows[k][1]);
                      sStDel.deleteRow(k + 1);
                    }
                  }
                }
              } catch (e) {}
            }
          }
        }
      }
      if (!deletedName) throw new Error('Akun karyawan tidak ditemukan.');
      return { success: true, message: 'Akun karyawan "' + deletedName + '" berhasil dihapus FULL PERMANEN.' };
    }

    let ownerName = '';
    let rootFolderId = '';
    let dbIds = [];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === targetId && String(rows[i][0]) === String(rows[i][5])) {
        ownerName = String(rows[i][1]);
        rootFolderId = String(rows[i][6] || '');
        dbIds = [rows[i][7], rows[i][8], rows[i][9]].map(x => String(x || '')).filter(Boolean);
        break;
      }
    }
    if (!ownerName) throw new Error('Akun Notaris tidak ditemukan.');

    let drivePermanent = true;
    if (rootFolderId) {
      const resDrv = permanentDeleteDriveItemGAS_(rootFolderId);
      if (!resDrv.permanent) drivePermanent = false;
    }
    dbIds.forEach(id => { permanentDeleteDriveItemGAS_(id); });

    let removedRows = 0;
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === targetId || String(rows[i][5]) === targetId) {
        sheet.deleteRow(i + 1);
        removedRows++;
      }
    }
    if (typeof removeStaffRoutingByNotarisId === 'function') {
      removeStaffRoutingByNotarisId(SpreadsheetApp.openById(authDbId), targetId);
    }

    return {
      success: true,
      drivePermanent: drivePermanent,
      message: 'Akun Notaris "' + ownerName + '" beserta ' + Math.max(0, removedRows - 1) + ' akun karyawan terkait telah dihapus PERMANEN.' +
        (drivePermanent ? ' (Folder Drive dihapus permanen tanpa masuk Sampah).' : ' (Aktifkan Services -> Drive API di Apps Script agar folder Drive juga terhapus permanen tanpa masuk Sampah).')
    };
  });
}

/**
 * Reset / Ganti Password Akun Notaris oleh Developer + Opsi Kirim Email
 */
function resetNotarisPasswordByDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') {
    throw new Error('Akses ditolak. Hanya untuk akun Developer.');
  }
  const targetId = String(payload.notarisId || '');
  const newPassword = String(payload.newPassword || '');
  const sendEmail = Boolean(payload.sendEmail);
  if (!targetId) throw new Error('ID Notaris tidak valid.');
  if (newPassword.length < 6) throw new Error('Kata sandi baru minimal 6 karakter.');

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    const rows = sheet.getDataRange().getValues();
    let ownerRowIdx = -1;
    let ownerRow = null;

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === targetId) {
        ownerRowIdx = i + 1;
        ownerRow = rows[i];
        break;
      }
    }
    if (ownerRowIdx === -1 || !ownerRow) throw new Error('Akun Notaris tidak ditemukan.');

    sheet.getRange(ownerRowIdx, 4).setValue(hashPassword(newPassword));

    let emailSent = false;
    const email = String(ownerRow[20] || '').trim();
    if (sendEmail && email && typeof sendNotarisNotificationEmail === 'function') {
      sendNotarisNotificationEmail(
        email,
        'Pembaruan Kata Sandi Akun Notaris — DN Smart',
        'PEMBARUAN KATA SANDI',
        'Kata Sandi Akun Kantor Anda Diperbarui',
        'Yth. <strong>' + String(ownerRow[16] || ownerRow[1]) + '</strong>,<br/>Developer telah memperbarui kata sandi akun Owner kantor Anda pada <strong>DN Smart</strong>:',
        [
          { label: 'ID Kantor', value: targetId },
          { label: 'Username Login', value: String(ownerRow[2]) },
          { label: 'Kata Sandi Baru', value: newPassword }
        ]
      );
      emailSent = true;
    }

    return {
      success: true,
      emailSent: emailSent,
      message: emailSent
        ? 'Password Notaris diperbarui & dikirim ke email ' + email + '.'
        : 'Password Notaris berhasil diperbarui.'
    };
  });
}


/**
 * Simpan Pengaturan Global Kontrol Masa Aktif, QRIS, Rekening Bank, Paket Biaya, & Rentang Notifikasi (Developer)
 */
function saveMaintenanceSettingsDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');

  return runWithLock(function() {
    const cur = typeof getMaintenanceConfigObj === 'function' ? getMaintenanceConfigObj() : {};
    let qrisFileId = cur.qrisFileId || '';

    if (payload.removeQris) {
      qrisFileId = '';
    } else if (payload.qrisData && payload.qrisData.base64) {
      const rootId = getScriptProp('DN_SMART_ROOT_ID');
      const rootFolder = DriveApp.getFolderById(rootId);
      const decoded = Utilities.base64Decode(payload.qrisData.base64);
      const mime = payload.qrisData.mimeType || 'image/png';
      const blob = Utilities.newBlob(decoded, mime, 'QRIS_DNSMART_' + Date.now() + '.png');
      qrisFileId = rootFolder.createFile(blob).getId();
    }

    const devEmail = String(payload.devEmail || cur.devEmail || 'ardinaka.digital@gmail.com').trim();
    const devWa = String(payload.devWa || '').replace(/[^\d+]/g, '');
    const bankAccounts = Array.isArray(payload.bankAccounts) ? payload.bankAccounts.filter(b => b && (b.bank || b.rek)) : [];
    const packages = Array.isArray(payload.packages) ? payload.packages.filter(p => p && p.label) : [];

    const newCfg = {
      devEmail: devEmail,
      devWa: devWa,
      qrisFileId: qrisFileId,
      bankAccounts: bankAccounts.length ? bankAccounts : [{ bank: 'Bank Mandiri', rek: '-', atasNama: 'Ardinaka Digital' }],
      packages: packages.length ? packages : [{ label: '1 Bulan', months: 1, price: 250000 }],
      warnDaysBefore: Math.max(0, Number(payload.warnDaysBefore !== undefined ? payload.warnDaysBefore : 10)),
      warnIntervalDays: Math.max(0, Number(payload.warnIntervalDays !== undefined ? payload.warnIntervalDays : 1)),
      quotaWarnRemainingPct: Math.max(1, Math.min(50, Number(payload.quotaWarnRemainingPct !== undefined ? payload.quotaWarnRemainingPct : 10)))
    };

    setScriptProp('DN_SMART_MAINT_CONFIG', JSON.stringify(newCfg));
    if (devEmail) setScriptProp('DN_SMART_DEV_EMAIL', devEmail);

    return {
      success: true,
      maintenanceConfig: typeof getMaintenancePublicConfigGAS === 'function' ? getMaintenancePublicConfigGAS() : newCfg,
      message: 'Pengaturan Kontrol Masa Aktif, Pembayaran & Notifikasi berhasil disimpan.'
    };
  });
}

/**
 * ACC & Perpanjang Otomatis Masa Aktif Notaris + Kirim Kuitansi JPG
 */

function resolveParentNotarisIdGAS_(authSS, rawId) {
  const target = String(rawId || '').trim();
  if (!target) return '';
  const uSheet = authSS.getSheetByName('Users_Notaris');
  const uRows = uSheet.getDataRange().getValues();
  for (let i = 1; i < uRows.length; i++) {
    if (String(uRows[i][0]) === target) {
      return String(uRows[i][5] || uRows[i][0]);
    }
  }
  const sRoute = authSS.getSheetByName('Staff_Routing');
  if (sRoute && sRoute.getLastRow() > 1) {
    const rRows = sRoute.getRange(1, 1, sRoute.getLastRow(), 4).getValues();
    for (let i = 1; i < rRows.length; i++) {
      if (String(rRows[i][3]) === target) {
        return String(rRows[i][1] || target);
      }
    }
  }
  return target;
}

function approveMaintenanceRequestDevGAS(token, payloadOrReqId) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');

  const isObj = payloadOrReqId && typeof payloadOrReqId === 'object';
  const reqId = isObj ? String(payloadOrReqId.reqId || '') : String(payloadOrReqId || '');
  const devNote = isObj ? String(payloadOrReqId.devNote || '').trim() : '';
  const receiptJpegBase64 = isObj ? String(payloadOrReqId.receiptJpegBase64 || '') : '';

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const reqRows = sheets.sReq.getDataRange().getValues();

    let targetRowIdx = -1;
    let reqData = null;
    for (let i = 1; i < reqRows.length; i++) {
      if (String(reqRows[i][0]) === reqId) {
        targetRowIdx = i + 1;
        reqData = reqRows[i];
        break;
      }
    }
    if (targetRowIdx === -1 || !reqData) throw new Error('Request perpanjangan tidak ditemukan.');
    const curStatus = String(reqData[11] || '');
    if (curStatus === 'APPROVED' || curStatus === 'DISETUJUI') throw new Error('Request ini sudah disetujui sebelumnya.');

    const notarisId = resolveParentNotarisIdGAS_(authSS, String(reqData[1]));
    const months = Math.max(1, Number(reqData[5]) || 1);
    const uSheet = authSS.getSheetByName('Users_Notaris');
    const uRows = uSheet.getDataRange().getValues();
    const tz = Session.getScriptTimeZone();

    let newExpStr = '';
    let ownerEmail = '';
    let ownerName = String(reqData[2]);

    for (let i = 1; i < uRows.length; i++) {
      if (String(uRows[i][0]) === notarisId && String(uRows[i][0]) === String(uRows[i][5])) {
        const curExpRaw = (uRows[i][13] instanceof Date)
          ? Utilities.formatDate(uRows[i][13], tz, 'yyyy-MM-dd')
          : String(uRows[i][13] || '').slice(0, 10);
        const today = new Date(); today.setHours(0, 0, 0, 0);
        let baseDate = today;
        if (/^\d{4}-\d{2}-\d{2}$/.test(curExpRaw)) {
          const parsedExp = new Date(curExpRaw + 'T00:00:00');
          if (parsedExp > today) baseDate = parsedExp;
        }
        baseDate.setMonth(baseDate.getMonth() + months);
        newExpStr = Utilities.formatDate(baseDate, tz, 'yyyy-MM-dd');
        uSheet.getRange(i + 1, 13).setValue('AKTIF');
        uSheet.getRange(i + 1, 14).setValue(newExpStr);
        ownerEmail = String(uRows[i][20] || '');
        ownerName = String(uRows[i][16] || uRows[i][1] || ownerName);
        break;
      }
    }
    if (!newExpStr) throw new Error('Akun Notaris induk tidak ditemukan.');

    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
    sheets.sReq.getRange(targetRowIdx, 12).setValue('APPROVED');
    sheets.sReq.getRange(targetRowIdx, 14).setValue(nowStr);
    sheets.sReq.getRange(targetRowIdx, 15).setValue(devNote);

    const attachments = [];
    let attachmentMeta = null;
    if (receiptJpegBase64) {
      const cleanB64 = receiptJpegBase64.replace(/^data:image\/\w+;base64,/, '');
      const fileName = 'Kuitansi_DN_Smart_' + reqId + '.jpg';
      const jpgBlob = Utilities.newBlob(Utilities.base64Decode(cleanB64), 'image/jpeg', fileName);
      attachments.push(jpgBlob);
      let fId = '';
      let fUrl = '';
      const rootId = getScriptProp('DN_SMART_ROOT_ID');
      if (rootId) {
        try {
          const f = DriveApp.getFolderById(rootId).createFile(jpgBlob);
          fId = f.getId();
          fUrl = f.getUrl();
        } catch (e) {}
      }
      attachmentMeta = { name: fileName, fileId: fId, url: fUrl };
    }

    let emailSentOk = false;
    if (typeof sendNotarisNotificationEmail === 'function') {
      const rowsEmail = [
        { label: 'ID Request / Kuitansi', value: reqId },
        { label: 'Paket Pemeliharaan', value: String(reqData[4]) + ' (' + months + ' Bulan)' },
        { label: 'Nominal Pembayaran', value: 'Rp ' + Math.round(Number(reqData[6]) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.') },
        { label: 'Masa Aktif Baru', value: 'Aktif s/d ' + newExpStr }
      ];
      if (devNote) rowsEmail.push({ label: 'Catatan Developer', value: devNote });
      emailSentOk = sendNotarisNotificationEmail(
        ownerEmail,
        'Kuitansi & Perpanjangan Pemeliharaan Disetujui — DN Smart (' + notarisId + ')',
        'PERPANJANGAN PEMELIHARAAN DISETUJUI',
        'Masa Pemeliharaan Kantor Anda Telah Diperpanjang',
        'Yth. <strong>' + ownerName + '</strong>,<br/>Pembayaran pemeliharaan Anda telah diverifikasi dan disetujui. Terlampir kuitansi resmi dalam format JPG.',
        rowsEmail,
        'Terima kasih atas kepercayaan Anda menggunakan layanan DN Smart.',
        attachments,
        attachmentMeta
      );
    }

    const emailNote = ownerEmail
      ? (emailSentOk ? ' (Kuitansi JPG terkirim ke ' + ownerEmail + ').' : ' (Kuitansi disimpan di Drive, pengiriman email gagal).')
      : ' (Email kantor belum diisi — kuitansi JPG disimpan di Drive).';
    return { success: true, message: 'Perpanjangan ' + ownerName + ' disetujui! Masa aktif baru s/d ' + newExpStr + emailNote };
  });
}

function pendingNegoMaintenanceRequestDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');
  const reqId = String(payload && payload.reqId || '');
  const devNote = String(payload && payload.devNote || '').trim();
  if (!devNote) throw new Error('Harap isi keterangan / catatan pending negosiasi untuk user.');

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const reqRows = sheets.sReq.getDataRange().getValues();
    const uRows = authSS.getSheetByName('Users_Notaris').getDataRange().getValues();
    const tz = Session.getScriptTimeZone();

    for (let i = 1; i < reqRows.length; i++) {
      if (String(reqRows[i][0]) === reqId) {
        const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
        const notarisId = resolveParentNotarisIdGAS_(authSS, String(reqRows[i][1]));
        sheets.sReq.getRange(i + 1, 12).setValue('PENDING_NEGO');
        sheets.sReq.getRange(i + 1, 14).setValue(nowStr);
        sheets.sReq.getRange(i + 1, 15).setValue(devNote);

        let ownerEmail = '';
        let ownerName = String(reqRows[i][2]);
        for (let u = 1; u < uRows.length; u++) {
          if (String(uRows[u][0]) === notarisId && String(uRows[u][0]) === String(uRows[u][5])) {
            ownerEmail = String(uRows[u][20] || '');
            ownerName = String(uRows[u][16] || uRows[u][1] || ownerName);
            break;
          }
        }
        if (ownerEmail && typeof sendNotarisNotificationEmail === 'function') {
          sendNotarisNotificationEmail(
            ownerEmail,
            'Pembaruan Status Perpanjangan (Pending / Negosiasi) — DN Smart (' + notarisId + ')',
            'STATUS PERPANJANGAN: PENDING / NEGOSIASI',
            'Konfirmasi Perpanjangan Memerlukan Tindak Lanjut',
            'Yth. <strong>' + ownerName + '</strong>,<br/>Pengajuan perpanjangan pemeliharaan Anda saat ini berstatus <strong>Pending / Negosiasi</strong> dengan catatan dari Developer:',
            [
              { label: 'ID Request', value: reqId },
              { label: 'Paket Diajukan', value: String(reqRows[i][4]) },
              { label: 'Catatan Developer', value: devNote }
            ],
            'Silakan hubungi Developer untuk klarifikasi atau penyesuaian pembayaran.'
          );
        }
        return { success: true, message: 'Status request ' + reqId + ' diubah ke PENDING_NEGO dan notifikasi dikirim ke kantor.' };
      }
    }
    throw new Error('Request tidak ditemukan.');
  });
}

function rejectMaintenanceRequestDevGAS(token, payloadOrReqId) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');
  const isObj = payloadOrReqId && typeof payloadOrReqId === 'object';
  const reqId = isObj ? String(payloadOrReqId.reqId || '') : String(payloadOrReqId || '');
  const devNote = isObj ? String(payloadOrReqId.devNote || '').trim() : '';

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const authSS = SpreadsheetApp.openById(authDbId);
    const sheets = ensureMaintenanceSheetsGAS_(authSS);
    const reqRows = sheets.sReq.getDataRange().getValues();
    const uRows = authSS.getSheetByName('Users_Notaris').getDataRange().getValues();
    const tz = Session.getScriptTimeZone();

    for (let i = 1; i < reqRows.length; i++) {
      if (String(reqRows[i][0]) === reqId) {
        const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
        const notarisId = resolveParentNotarisIdGAS_(authSS, String(reqRows[i][1]));
        sheets.sReq.getRange(i + 1, 12).setValue('REJECTED');
        sheets.sReq.getRange(i + 1, 14).setValue(nowStr);
        sheets.sReq.getRange(i + 1, 15).setValue(devNote);

        let ownerEmail = '';
        let ownerName = String(reqRows[i][2]);
        for (let u = 1; u < uRows.length; u++) {
          if (String(uRows[u][0]) === notarisId && String(uRows[u][0]) === String(uRows[u][5])) {
            ownerEmail = String(uRows[u][20] || '');
            ownerName = String(uRows[u][16] || uRows[u][1] || ownerName);
            break;
          }
        }
        if (ownerEmail && typeof sendNotarisNotificationEmail === 'function') {
          sendNotarisNotificationEmail(
            ownerEmail,
            'Pengajuan Perpanjangan Ditolak — DN Smart (' + notarisId + ')',
            'STATUS PERPANJANGAN: DITOLAK',
            'Pengajuan Perpanjangan Belum Dapat Disetujui',
            'Yth. <strong>' + ownerName + '</strong>,<br/>Mohon maaf, pengajuan perpanjangan pemeliharaan Anda belum dapat kami setujui:',
            [
              { label: 'ID Request', value: reqId },
              { label: 'Paket Diajukan', value: String(reqRows[i][4]) },
              { label: 'Alasan / Catatan', value: devNote || 'Bukti atau nominal pembayaran belum sesuai.' }
            ],
            'Silakan lakukan konfirmasi ulang atau hubungi Developer DN Smart.'
          );
        }
        return { success: true, message: 'Request ' + reqId + ' ditandai DITOLAK dan email pemberitahuan telah dikirim.' };
      }
    }
    throw new Error('Request tidak ditemukan.');
  });
}

/**
 * Cetak & Kirim Kuitansi Pembayaran Otomatis (JPG) oleh Developer
 */
function sendManualReceiptDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');

  const notarisId = String(payload.notarisId || '').trim();
  const namaKantor = String(payload.namaKantor || '').trim() || notarisId;
  const keterangan = String(payload.keterangan || '').trim();
  const nominal = Number(payload.nominal) || 0;
  const metodeBayar = String(payload.metodeBayar || 'Transfer / QRIS').trim();
  const emailTujuan = String(payload.emailTujuan || '').trim();
  const receiptJpegBase64 = String(payload.receiptJpegBase64 || '');
  const receiptNo = String(payload.receiptNo || ('KWT-' + Date.now()));

  if (!emailTujuan || emailTujuan.indexOf('@') === -1) throw new Error('Email tujuan tidak valid.');
  if (!receiptJpegBase64) throw new Error('Data gambar kuitansi JPG belum terbentuk.');

  const cleanB64 = receiptJpegBase64.replace(/^data:image\/\w+;base64,/, '');
  const jpgBlob = Utilities.newBlob(Utilities.base64Decode(cleanB64), 'image/jpeg', 'Kuitansi_' + receiptNo + '.jpg');

  const rootId = getScriptProp('DN_SMART_ROOT_ID');
  let driveFileId = '';
  let driveUrl = '';
  if (rootId) {
    try {
      const f = DriveApp.getFolderById(rootId).createFile(jpgBlob);
      driveFileId = f.getId();
      driveUrl = f.getUrl();
    } catch (e) {}
  }
  const attachmentMeta = { name: 'Kuitansi_' + receiptNo + '.jpg', fileId: driveFileId, url: driveUrl };

  if (typeof sendNotarisNotificationEmail === 'function') {
    sendNotarisNotificationEmail(
      emailTujuan,
      'Kuitansi Pembayaran Resmi — DN Smart (' + receiptNo + ')',
      'KUITANSI PEMBAYARAN RESMI',
      'Kuitansi Pembayaran Layanan DN Smart',
      'Yth. <strong>' + namaKantor + '</strong>,<br/>Terima kasih atas pembayaran Anda. Terlampir kuitansi resmi pembayaran dalam format JPG:',
      [
        { label: 'No. Kuitansi', value: receiptNo },
        { label: 'Kantor / Penerima', value: namaKantor + (notarisId ? ' (' + notarisId + ')' : '') },
        { label: 'Keterangan', value: keterangan || 'Pemeliharaan / Layanan Cloud DN Smart' },
        { label: 'Nominal', value: 'Rp ' + Math.round(nominal).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.') },
        { label: 'Metode Pembayaran', value: metodeBayar }
      ],
      'Simpan kuitansi JPG terlampir sebagai bukti pembayaran yang sah.',
      [jpgBlob],
      attachmentMeta
    );
  }

  return {
    success: true,
    driveUrl: driveUrl,
    message: 'Kuitansi JPG (' + receiptNo + ') berhasil dikirim ke ' + emailTujuan + '!'
  };
}

/**
 * Ambil detail lengkap kantor Notaris + Logo (lazy load saat diklik)
 */
function getTenantDetailByDevGAS(token, notarisId) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');
  const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
  const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
  if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(sheet);
  const rows = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) === String(notarisId) && String(r[0]) === String(r[5])) {
      const expStr = (r[13] instanceof Date) ? Utilities.formatDate(r[13], tz, 'yyyy-MM-dd') : String(r[13] || '').slice(0, 10);
      const logoFileId = String(r[17] || '');
      let logoDataUrl = '';
      if (logoFileId && typeof getLogoDataUrlById === 'function') {
        logoDataUrl = getLogoDataUrlById(logoFileId);
      }
      return {
        notarisId: String(r[0]),
        namaNotaris: String(r[1] || ''),
        username: String(r[2] || ''),
        status: String(r[12] || 'AKTIF'),
        expiredAt: expStr,
        quotaLimitMb: Number(r[14]) || 1024,
        namaNotarisPpat: String(r[16] || ''),
        logoFileId: logoFileId,
        logoDataUrl: logoDataUrl,
        alamatKantor: String(r[19] || ''),
        email: String(r[20] || ''),
        noWa: String(r[21] || '')
      };
    }
  }
  throw new Error('Akun Notaris tidak ditemukan.');
}

/**
 * Update profil kantor Notaris oleh Developer (Email, Alamat, WA, Nama) + Opsional kirim email
 */
function updateTenantProfileByDevGAS(token, payload) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');
  const notarisId = String(payload.notarisId || '').trim();
  const namaNotaris = String(payload.namaNotaris || '').trim();
  const namaNotarisPpat = String(payload.namaNotarisPpat || '').trim();
  const email = String(payload.email || '').trim();
  const noWa = String(payload.noWa || '').trim();
  const alamatKantor = String(payload.alamatKantor || '').trim();
  const sendEmail = Boolean(payload.sendEmail);

  return runWithLock(function() {
    const authDbId = getScriptProp('DN_SMART_AUTH_DB_ID');
    const sheet = SpreadsheetApp.openById(authDbId).getSheetByName('Users_Notaris');
    if (typeof ensureAuthSchemaCols === 'function') ensureAuthSchemaCols(sheet);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === notarisId && String(rows[i][0]) === String(rows[i][5])) {
        if (namaNotaris) sheet.getRange(i + 1, 2).setValue(namaNotaris);
        sheet.getRange(i + 1, 17).setValue(namaNotarisPpat);
        sheet.getRange(i + 1, 20).setValue(alamatKantor);
        sheet.getRange(i + 1, 21).setValue(email);
        sheet.getRange(i + 1, 22).setValue(noWa);

        let emailNote = '';
        if (sendEmail) {
          if (email && typeof sendNotarisNotificationEmail === 'function') {
            const ok = sendNotarisNotificationEmail(
              email,
              'Pembaruan Profil Kantor Notaris — DN Smart (' + notarisId + ')',
              'PEMBARUAN PROFIL KANTOR',
              'Data Profil Kantor Anda Telah Diperbarui',
              'Yth. <strong>' + (namaNotarisPpat || namaNotaris || notarisId) + '</strong>,<br/>Developer telah memperbarui data profil kantor Anda pada sistem <strong>DN Smart</strong>:',
              [
                { label: 'ID Kantor', value: notarisId },
                { label: 'Nama Kantor', value: namaNotaris || String(rows[i][1]) },
                { label: 'Nama Notaris & PPAT', value: namaNotarisPpat || '-' },
                { label: 'Email Resmi', value: email },
                { label: 'No. WhatsApp', value: noWa || '-' },
                { label: 'Alamat Kantor', value: alamatKantor || '-' }
              ],
              'Periksa kembali data di atas. Jika ada perubahan, hubungi Developer.'
            );
            emailNote = ok ? ' Notifikasi terkirim ke ' + email + '.' : ' Gagal mengirim notifikasi email.';
          } else {
            emailNote = ' Email kosong sehingga notifikasi tidak terkirim.';
          }
        }
        return { success: true, message: 'Profil kantor ' + (namaNotaris || notarisId) + ' berhasil diperbarui.' + emailNote };
      }
    }
    throw new Error('Akun Notaris tidak ditemukan.');
  });
}

/**
 * Preview / Download lampiran dari Google Drive berdasarkan File ID
 */
function getEmailAttachmentPreviewDevGAS(token, fileId) {
  const session = getSessionFromToken(token);
  if (session.role !== 'Developer') throw new Error('Akses ditolak.');
  if (!fileId) throw new Error('File ID lampiran kosong.');
  const f = DriveApp.getFileById(String(fileId));
  const blob = f.getBlob();
  const mime = blob.getContentType() || 'image/jpeg';
  const b64 = Utilities.base64Encode(blob.getBytes());
  return {
    name: f.getName(),
    mimeType: mime,
    dataUrl: 'data:' + mime + ';base64,' + b64,
    url: f.getUrl()
  };
}
