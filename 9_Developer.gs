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
function getDeveloperDashboard(token) {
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

  const tenants = [];
  let totalUsedBytesAll = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]) !== String(r[5])) continue;

    let usedBytes = 0;
    try {
      const folder = DriveApp.getFolderById(String(r[6]));
      usedBytes = hitungUkuranFolderBytes(folder);
    } catch (e) {
      usedBytes = 0;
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
      sisaHari: diffDays,
      usedBytes: usedBytes,
      usedMb: usedMb,
      usedLabel: formatUkuranMemori(usedBytes),
      quotaLimitMb: quotaLimitMb,
      quotaLabel: quotaLimitMb >= 1024 ? (quotaLimitMb / 1024).toFixed(2) + ' GB' : quotaLimitMb + ' MB',
      usagePct: quotaLimitMb > 0 ? Math.min(100, Math.round((usedMb / quotaLimitMb) * 100)) : 0
    });
  }

  return {
    totalTenants: Number(tenants.length) || 0,
    totalUsedLabel: String(formatUkuranMemori(totalUsedBytesAll) || '0 B'),
    devEmail: String(getScriptProp('DN_SMART_DEV_EMAIL') || ''),
    tenants: tenants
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
    const staffRowIdx = authSheet.getLastRow() + 1;
    authSheet.getRange(staffRowIdx, 22).setNumberFormat('@');
    authSheet.getRange(staffRowIdx, 1, 1, 22).setValues([[
      staffId, 'Staf Admin Demo ' + suffix, staffUsername, hashPassword(staffPass), 'Staf / Karyawan',
      notarisId, String(ownerRow[6]), String(ownerRow[7]), String(ownerRow[8]),
      String(ownerRow[9]), String(ownerRow[10]), String(ownerRow[11]), 'AKTIF',
      String(ownerRow[13]), Number(ownerRow[14]) || 1024, nowStr,
      String(ownerRow[16]), String(ownerRow[17] || ''), JSON.stringify(staffPerms),
      String(ownerRow[19] || ''), 'staf' + suffix + '@dnsmart.local', '08199887' + suffix
    ]]);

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
  const newPassword = String(payload.newPassword || '');
  const devEmail = String(payload.email || '').trim();
  const sendEmail = Boolean(payload.sendEmail);

  if (!oldPassword) throw new Error('Kata sandi lama Developer wajib diisi.');
  if (newPassword.length < 6) throw new Error('Kata sandi baru minimal 6 karakter.');

  const currentHash = getScriptProp('DN_SMART_DEV_PASS_HASH') || '';
  if (hashPassword(oldPassword) !== currentHash) {
    throw new Error('Kata sandi lama Developer tidak sesuai.');
  }

  setScriptProp('DN_SMART_DEV_PASS_HASH', hashPassword(newPassword));
  if (devEmail) setScriptProp('DN_SMART_DEV_EMAIL', devEmail);

  let emailSent = false;
  const targetEmail = devEmail || getScriptProp('DN_SMART_DEV_EMAIL') || '';
  if (sendEmail && targetEmail && typeof sendNotarisNotificationEmail === 'function') {
    sendNotarisNotificationEmail(
      targetEmail,
      'Konfirmasi Update Password Developer — DN Smart',
      'KEAMANAN AKUN DEVELOPER',
      'Kata Sandi Developer Berhasil Diperbarui',
      'Halo <strong>Developer</strong>,<br/>Kata sandi akses panel kontrol <strong>DN Smart</strong> baru saja diperbarui:',
      [
        { label: 'Username Developer', value: String(getScriptProp('DN_SMART_DEV_USER') || session.username) },
        { label: 'Kata Sandi Baru', value: newPassword },
        { label: 'Waktu Perubahan', value: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm') }
      ]
    );
    emailSent = true;
  }

  return {
    success: true,
    emailSent: emailSent,
    message: emailSent
      ? 'Password Developer diperbarui & notifikasi terkirim ke ' + targetEmail + '.'
      : 'Password Developer berhasil diperbarui.'
  };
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
