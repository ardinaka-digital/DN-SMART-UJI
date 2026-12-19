// =====================================================================
// FILE: 3_Dokumen_Box.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Menu 3 (Order_Akad_Docs, Notary_Steps, Box Arsip, Sinkronisasi
//         Drive Order & Upload Lampiran) + Validasi RBAC
// =====================================================================

function setupSheetMenu3(detailSS) {
  let sAkad = detailSS.getSheetByName('Order_Akad_Docs');
  if (!sAkad) sAkad = detailSS.insertSheet('Order_Akad_Docs');
  if (sAkad.getLastRow() === 0) {
    sAkad.getRange(1, 1, 1, 9).setValues([[
      'akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number'
    ]]);
    sAkad.setFrozenRows(1);
  } else if (sAkad.getLastColumn() < 9) {
    sAkad.getRange(1, 7, 1, 3).setValues([['fisik_status', 'doc_type', 'ref_number']]);
  }

  let sSteps = detailSS.getSheetByName('Notary_Steps');
  if (!sSteps) sSteps = detailSS.insertSheet('Notary_Steps');
  if (sSteps.getLastRow() === 0) {
    sSteps.getRange(1, 1, 1, 5).setValues([[
      'step_id', 'order_id', 'step_order', 'label', 'done'
    ]]);
    sSteps.setFrozenRows(1);
  }

  let sFiles = detailSS.getSheetByName('Order_Files');
  if (!sFiles) sFiles = detailSS.insertSheet('Order_Files');
  if (sFiles.getLastRow() === 0) {
    sFiles.getRange(1, 1, 1, 7).setValues([[
      'file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at', 'custom_title'
    ]]);
    sFiles.setFrozenRows(1);
  } else if (sFiles.getLastColumn() < 7) {
    sFiles.getRange(1, 7).setValue('custom_title');
  }
}

/**
 * Cari folder Drive milik Order (via drive_folder_id atau scan folder Berkas Notaris)
 */
function findOrderFolderMenu3_(session, sOrders, orderRows, foundRow, orderId, folderId) {
  let orderFolder = null;
  if (folderId) {
    try { orderFolder = DriveApp.getFolderById(String(folderId).trim()); } catch (e) { orderFolder = null; }
  }
  if (!orderFolder && session.berkasFolderId) {
    try {
      const berkasRoot = DriveApp.getFolderById(session.berkasFolderId);
      const prefix = String(orderId).trim();
      const rootSub = berkasRoot.getFolders();
      while (rootSub.hasNext() && !orderFolder) {
        const f = rootSub.next();
        const fName = f.getName();
        if (fName === prefix || fName.indexOf(prefix + ' -') === 0 || fName.indexOf(prefix + '_') === 0) {
          orderFolder = f;
          break;
        }
        if (/^\d{4}$/.test(fName)) {
          const yearSub = f.getFolders();
          while (yearSub.hasNext()) {
            const yf = yearSub.next();
            const yfName = yf.getName();
            if (yfName === prefix || yfName.indexOf(prefix + ' -') === 0 || yfName.indexOf(prefix + '_') === 0) {
              orderFolder = yf;
              break;
            }
          }
        }
      }
      if (orderFolder && foundRow > 0 && sOrders) {
        sOrders.getRange(foundRow, 17).setValue(orderFolder.getId());
      }
    } catch (e) {}
  }
  return orderFolder;
}

/**
 * Gabungkan file dari Sheet Order_Files + Scan langsung isi Folder Drive Order
 */
function collectOrderFilesFromDriveAndSheet_(orderFolder, orderId, detailSS) {
  const cleanOrderId = String(orderId || '').trim();
  const uploads = { konsumen: [], perusahaan: [], agunan: [], lainnya: [], tanda_terima: [] };
  const seenIds = {};
  let sFiles = detailSS.getSheetByName('Order_Files');
  if (!sFiles) {
    sFiles = detailSS.insertSheet('Order_Files');
    sFiles.getRange(1, 1, 1, 7).setValues([['file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at', 'custom_title']]);
    sFiles.setFrozenRows(1);
  } else if (sFiles.getLastColumn() < 7) {
    sFiles.getRange(1, 7).setValue('custom_title');
  }

  const fileRows = sFiles.getDataRange().getValues();
  for (let i = 1; i < fileRows.length; i++) {
    const r = fileRows[i];
    if (String(r[1] || '').trim() !== cleanOrderId) continue;
    const fId = String(r[0] || '').trim();
    if (!fId || seenIds[fId]) continue;
    let bucket = String(r[2] || 'konsumen').trim().toLowerCase();
    if (['konsumen', 'perusahaan', 'agunan', 'lainnya', 'tanda_terima'].indexOf(bucket) === -1) bucket = 'konsumen';
    seenIds[fId] = true;
    uploads[bucket].push({
      fileId: fId,
      bucket: bucket,
      name: String(r[3] || 'Dokumen'),
      url: String(r[4] || ('https://drive.google.com/file/d/' + fId + '/view')),
      uploadedAt: String(r[5] || ''),
      customTitle: String(r[6] || '')
    });
  }

  let syncedCount = 0;
  if (orderFolder) {
    const subBucketMap = {
      '01_Konsumen_SPPK': 'konsumen',
      '02_Perusahaan_Mitra': 'perusahaan',
      '03_Sertifikat_Objek': 'agunan',
      '04_Lampiran_Lainnya': 'lainnya',
      '05_Tanda_Terima_Balik': 'tanda_terima'
    };

    const pushDriveFile = function(fileObj, bucketName) {
      const fId = fileObj.getId();
      if (seenIds[fId]) return;
      seenIds[fId] = true;
      const fName = fileObj.getName();
      const fUrl = fileObj.getUrl();
      let fDate = '';
      try {
        fDate = Utilities.formatDate(fileObj.getDateCreated(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      } catch (e) {
        fDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      }
      uploads[bucketName].push({
        fileId: fId,
        bucket: bucketName,
        name: fName,
        url: fUrl,
        uploadedAt: fDate,
        customTitle: ''
      });
      sFiles.appendRow([fId, cleanOrderId, bucketName, fName, fUrl, fDate, '']);
      syncedCount++;
    };

    const rootFiles = orderFolder.getFiles();
    while (rootFiles.hasNext()) {
      pushDriveFile(rootFiles.next(), 'konsumen');
    }

    const subFolders = orderFolder.getFolders();
    while (subFolders.hasNext()) {
      const sf = subFolders.next();
      const sfName = sf.getName();
      const bucketName = subBucketMap[sfName] || (
        sfName.toLowerCase().indexOf('tanda') > -1 || sfName.toLowerCase().indexOf('terima') > -1 ? 'tanda_terima' :
        sfName.toLowerCase().indexOf('lain') > -1 ? 'lainnya' :
        sfName.toLowerCase().indexOf('perusahaan') > -1 || sfName.toLowerCase().indexOf('mitra') > -1 ? 'perusahaan' :
        sfName.toLowerCase().indexOf('sertifikat') > -1 || sfName.toLowerCase().indexOf('agunan') > -1 || sfName.toLowerCase().indexOf('objek') > -1 ? 'agunan' :
        'konsumen'
      );
      const sfFiles = sf.getFiles();
      while (sfFiles.hasNext()) {
        pushDriveFile(sfFiles.next(), bucketName);
      }
    }
  }

  const totalFiles = uploads.konsumen.length + uploads.perusahaan.length + uploads.agunan.length + uploads.lainnya.length + uploads.tanda_terima.length;
  return { uploads: uploads, totalFiles: totalFiles, syncedCount: syncedCount };
}

/**
 * Sinkronkan & ambil daftar file Drive terbaru untuk 1 Order di Menu 3
 */
function syncAndGetOrderFilesMenu3GAS(token, orderId) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu3', 'canView');
  if (!orderId) throw new Error('Order ID tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu3(detailSS);

    const cleanOrderId = String(orderId).trim();
    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    let folderId = '';
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0] || '').trim() === cleanOrderId) {
        foundRow = i + 1;
        folderId = String(orderRows[i][16] || '').trim();
        break;
      }
    }
    if (foundRow === -1) throw new Error('Order ' + cleanOrderId + ' tidak ditemukan di database.');

    const orderFolder = findOrderFolderMenu3_(session, sOrders, orderRows, foundRow, cleanOrderId, folderId);
    const result = collectOrderFilesFromDriveAndSheet_(orderFolder, cleanOrderId, detailSS);

    return {
      success: true,
      orderId: cleanOrderId,
      driveFolderId: orderFolder ? orderFolder.getId() : '',
      driveFolderUrl: orderFolder ? orderFolder.getUrl() : '',
      uploads: result.uploads,
      totalFiles: result.totalFiles,
      syncedCount: result.syncedCount
    };
  });
}

function saveDokumenBoxMenu3GAS(token, payload) {
  const session = getSessionFromToken(token);
  const canEdit = session.isOwner || Boolean(session.permissions?.actions?.canEdit);
  const canBox = session.isOwner || Boolean(session.permissions?.actions?.canManageBox);
  if (!canEdit && !canBox) {
    throw new Error('Anda tidak memiliki izin mengubah Dokumen atau Box Arsip. Hubungi Owner Notaris.');
  }
  if (!payload || !payload.orderId) throw new Error('Order ID tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu3(detailSS);

    const orderId = String(payload.orderId).trim();
    const nowDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0] || '').trim() === orderId) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) throw new Error('Order ' + orderId + ' tidak ditemukan di database.');

    const prevInBox = orderRows[foundRow - 1][14] === true || orderRows[foundRow - 1][14] === 'TRUE';
    const prevBoxNo = String(orderRows[foundRow - 1][15] || '').trim();
    const inBox = Boolean(payload.inBox);
    const boxNumber = String(payload.boxNumber || '').trim();
    if (inBox !== prevInBox || boxNumber !== prevBoxNo) {
      assertStaffPermissionGAS(session, 'menu3', 'canManageBox');
    }
    sOrders.getRange(foundRow, 15, 1, 2).setValues([[inBox, boxNumber]]);
    sOrders.getRange(foundRow, 19).setValue(nowTs);

    if (canEdit) {
      const sAkad = detailSS.getSheetByName('Order_Akad_Docs');
      const akadRows = sAkad.getDataRange().getValues();
      const akadHeader = ['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number'];
      const keptAkad = [akadHeader];
      for (let i = 1; i < akadRows.length; i++) {
        if (String(akadRows[i][1] || '').trim() !== orderId) {
          const oldR = akadRows[i];
          keptAkad.push([
            oldR[0] || '', oldR[1] || '', oldR[2] || '', oldR[3] || 'di_mitra',
            oldR[4] || '', oldR[5] || '', oldR[6] || 'belum', oldR[7] || 'awal', oldR[8] || ''
          ]);
        }
      }
      (payload.akadBroughtDocs || []).forEach((d, idx) => {
        keptAkad.push([
          d.id || ('AD-' + Date.now() + '-' + idx), orderId, d.name || '',
          d.status || 'di_mitra', d.updatedAt || nowDate, d.note || '',
          d.fisikStatus || 'belum', d.docType || 'awal', d.refNumber || ''
        ]);
      });
      sAkad.clearContents();
      if (keptAkad.length > 0) sAkad.getRange(1, 1, keptAkad.length, 9).setValues(keptAkad);

      const sSteps = detailSS.getSheetByName('Notary_Steps');
      const stepRows = sSteps.getDataRange().getValues();
      const stepHeader = stepRows.length ? stepRows[0] : ['step_id', 'order_id', 'step_order', 'label', 'done'];
      const keptSteps = [stepHeader];
      for (let i = 1; i < stepRows.length; i++) {
        if (String(stepRows[i][1] || '').trim() !== orderId) keptSteps.push(stepRows[i]);
      }
      (payload.steps || []).forEach((st, idx) => {
        keptSteps.push([
          st.id || ('ST-' + Date.now() + '-' + idx), orderId, idx + 1,
          st.label || '', Boolean(st.done)
        ]);
      });
      sSteps.clearContents();
      if (keptSteps.length > 0) sSteps.getRange(1, 1, keptSteps.length, 5).setValues(keptSteps);
    }

    if (typeof appendActivityLog_ === 'function') {
      const boxNote = (payload && payload.inBox) ? ('Masuk Box: ' + (payload.boxNumber || 'TERARSIP')) : 'Belum masuk box';
      const docCount = (payload && Array.isArray(payload.akadBroughtDocs)) ? payload.akadBroughtDocs.length : 0;
      const stepCount = (payload && Array.isArray(payload.notarySteps)) ? payload.notarySteps.length : 0;
      appendActivityLog_(session, orderId, 'SIMPAN DOKUMEN & BOX', boxNote + ' | ' + docCount + ' dok akad, ' + stepCount + ' langkah kantor.');
    }
    return { success: true, message: 'Dokumen & status Box Arsip untuk ' + orderId + ' berhasil disimpan.' };
  });
}

/**
 * Upload lampiran file langsung dari Menu 3 (Dokumen & Box) ke folder Drive Order
 */
function uploadOrderFilesMenu3GAS(token, orderId, bucket, filesList) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu3', 'canUploadFile');
  if (!orderId || !filesList || !filesList.length) throw new Error('Data file upload tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu3(detailSS);

    const cleanOrderId = String(orderId).trim();
    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    let folderId = '';
    let konsumenName = 'Konsumen';
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0] || '').trim() === cleanOrderId) {
        foundRow = i + 1;
        konsumenName = String(orderRows[i][1] || 'Konsumen');
        folderId = String(orderRows[i][16] || '').trim();
        break;
      }
    }
    if (foundRow === -1) throw new Error('Order ' + cleanOrderId + ' tidak ditemukan.');

    let orderFolder = findOrderFolderMenu3_(session, sOrders, orderRows, foundRow, cleanOrderId, folderId);
    if (!orderFolder) {
      const berkasRoot = DriveApp.getFolderById(session.berkasFolderId);
      const tahun = String(new Date().getFullYear());
      const yearIt = berkasRoot.getFoldersByName(tahun);
      const yearFolder = yearIt.hasNext() ? yearIt.next() : berkasRoot.createFolder(tahun);
      const safeName = konsumenName.replace(/[\\/:*?"<>|]/g, '_');
      orderFolder = yearFolder.createFolder(cleanOrderId + ' - ' + safeName);
      sOrders.getRange(foundRow, 17).setValue(orderFolder.getId());
    }

    const normalized = filesList.map(f => ({
      bucket: bucket || f.bucket || 'konsumen',
      name: f.name,
      mimeType: f.mimeType,
      size: f.size,
      base64: f.base64,
      customTitle: String(f.customTitle || '').trim()
    }));
    uploadFilesToOrderFolderGAS(session, orderFolder, cleanOrderId, detailSS, normalized);

    const synced = collectOrderFilesFromDriveAndSheet_(orderFolder, cleanOrderId, detailSS);

    if (typeof appendActivityLog_ === 'function') {
      const names = normalized.map(function(x) { return x.name || 'file'; }).slice(0, 5).join(', ');
      appendActivityLog_(session, cleanOrderId, 'UPLOAD LAMPIRAN DRIVE', normalized.length + ' file (' + String(bucket || 'konsumen') + '): ' + names);
    }
    return {
      success: true,
      message: normalized.length + ' file berhasil diupload ke Drive Order ' + cleanOrderId + '.',
      uploads: synced.uploads,
      driveFolderId: orderFolder.getId(),
      driveFolderUrl: orderFolder.getUrl()
    };
  });
}


/**
 * Helper hapus file Drive permanen (bypass Trash) menggunakan Advanced Drive Service (v2/v3)
 */
function permanentlyDeleteDriveFile_(fileId) {
  const cleanId = String(fileId || '').trim();
  if (!cleanId) return;
  if (typeof Drive === 'undefined' || !Drive || !Drive.Files) {
    throw new Error('Layanan Drive API belum diaktifkan di Apps Script (menu Services -> + -> Drive API).');
  }
  try {
    if (typeof Drive.Files.remove === 'function') {
      Drive.Files.remove(cleanId);
    } else if (typeof Drive.Files.delete === 'function') {
      Drive.Files.delete(cleanId);
    } else {
      throw new Error('Metode hapus permanen Drive API tidak tersedia.');
    }
  } catch (e) {
    const msg = String((e && e.message) || e || '');
    if (msg.toLowerCase().indexOf('file not found') > -1 || msg.toLowerCase().indexOf('404') > -1) {
      return; // File sudah tidak ada di Drive
    }
    throw e;
  }
}

function clearStorageCacheMenu3_(session) {
  try {
    if (session && session.rootFolderId) {
      CacheService.getScriptCache().remove('DN_STORAGE_' + String(session.rootFolderId));
    }
  } catch (e) {}
}

/**
 * Hapus permanen satu atau banyak lampiran file Drive sekaligus di Menu 3
 */
function deleteOrderFilesPermanentMenu3GAS(token, orderId, fileIds) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu3', 'canDeletePermanent');
  const cleanOrderId = String(orderId || '').trim();
  const ids = Array.isArray(fileIds) ? fileIds.map(x => String(x || '').trim()).filter(Boolean) : [];
  if (!cleanOrderId || !ids.length) throw new Error('Pilih minimal 1 file untuk dihapus.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu3(detailSS);

    const idSet = {};
    ids.forEach(id => { idSet[id] = true; });

    ids.forEach(fId => {
      permanentlyDeleteDriveFile_(fId);
    });

    const sFiles = detailSS.getSheetByName('Order_Files');
    if (sFiles && sFiles.getLastRow() > 1) {
      const rows = sFiles.getDataRange().getValues();
      const header = ['file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at', 'custom_title'];
      const kept = [header];
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const rFileId = String(r[0] || '').trim();
        const rOrderId = String(r[1] || '').trim();
        if (rOrderId === cleanOrderId && idSet[rFileId]) continue;
        kept.push([r[0] || '', r[1] || '', r[2] || 'konsumen', r[3] || '', r[4] || '', r[5] || '', r[6] || '']);
      }
      sFiles.clearContents();
      if (kept.length > 0) sFiles.getRange(1, 1, kept.length, 7).setValues(kept);
    }

    clearStorageCacheMenu3_(session);

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1, folderId = '';
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0] || '').trim() === cleanOrderId) {
        foundRow = i + 1;
        folderId = String(orderRows[i][16] || '').trim();
        break;
      }
    }
    const orderFolder = foundRow > -1 ? findOrderFolderMenu3_(session, sOrders, orderRows, foundRow, cleanOrderId, folderId) : null;
    const synced = collectOrderFilesFromDriveAndSheet_(orderFolder, cleanOrderId, detailSS);

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOrderId, 'HAPUS PERMANEN FILE', ids.length + ' file lampiran dihapus permanen dari Drive & Order_Files.');
    }
    return {
      success: true,
      message: ids.length + ' file berhasil dihapus permanen.',
      uploads: synced.uploads,
      totalFiles: synced.totalFiles
    };
  });
}

/**
 * Timpa satu lampiran file Drive lama dengan file baru di Menu 3
 */
function replaceOrderFileMenu3GAS(token, orderId, oldFileId, filePayload) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu3', 'canUploadFile');
  assertStaffPermissionGAS(session, 'menu3', 'canEdit');

  const cleanOrderId = String(orderId || '').trim();
  const cleanOldId = String(oldFileId || '').trim();
  if (!cleanOrderId || !cleanOldId || !filePayload || !filePayload.base64) {
    throw new Error('Data penggantian file tidak lengkap.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu3(detailSS);

    const newBytes = Number(filePayload.size) || 0;
    if (typeof cekKuotaNotarisAman === 'function') cekKuotaNotarisAman(session, newBytes);

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1, folderId = '', konsumenName = 'Konsumen';
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0] || '').trim() === cleanOrderId) {
        foundRow = i + 1;
        konsumenName = String(orderRows[i][1] || 'Konsumen');
        folderId = String(orderRows[i][16] || '').trim();
        break;
      }
    }
    if (foundRow === -1) throw new Error('Order ' + cleanOrderId + ' tidak ditemukan.');

    let orderFolder = findOrderFolderMenu3_(session, sOrders, orderRows, foundRow, cleanOrderId, folderId);
    if (!orderFolder) {
      const berkasRoot = DriveApp.getFolderById(session.berkasFolderId);
      const tahun = String(new Date().getFullYear());
      const yearIt = berkasRoot.getFoldersByName(tahun);
      const yearFolder = yearIt.hasNext() ? yearIt.next() : berkasRoot.createFolder(tahun);
      const safeName = konsumenName.replace(/[\/:*?"<>|]/g, '_');
      orderFolder = yearFolder.createFolder(cleanOrderId + ' - ' + safeName);
      sOrders.getRange(foundRow, 17).setValue(orderFolder.getId());
    }

    const sFiles = detailSS.getSheetByName('Order_Files');
    const rows = sFiles.getDataRange().getValues();
    let targetRow = -1;
    let bucket = String(filePayload.bucket || 'konsumen').trim().toLowerCase();
    let customTitle = String(filePayload.customTitle || '').trim();

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === cleanOldId && String(rows[i][1] || '').trim() === cleanOrderId) {
        targetRow = i + 1;
        bucket = String(rows[i][2] || bucket).trim().toLowerCase();
        if (!customTitle) customTitle = String(rows[i][6] || '').trim();
        break;
      }
    }

    const subNames = {
      konsumen: '01_Konsumen_SPPK',
      perusahaan: '02_Perusahaan_Mitra',
      agunan: '03_Sertifikat_Objek',
      lainnya: '04_Lampiran_Lainnya',
      tanda_terima: '05_Tanda_Terima_Balik'
    };
    const subName = subNames[bucket] || subNames.konsumen;
    const it = orderFolder.getFoldersByName(subName);
    const destFolder = it.hasNext() ? it.next() : orderFolder.createFolder(subName);

    // Upload file baru dulu agar jika gagal file lama tidak hilang
    const decoded = Utilities.base64Decode(filePayload.base64);
    const blob = Utilities.newBlob(decoded, filePayload.mimeType || 'application/octet-stream', filePayload.name);
    const newFile = destFolder.createFile(blob);
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

    if (targetRow > 0) {
      sFiles.getRange(targetRow, 1, 1, 7).setValues([[
        newFile.getId(), cleanOrderId, bucket, filePayload.name, newFile.getUrl(), nowStr, customTitle
      ]]);
    } else {
      sFiles.appendRow([newFile.getId(), cleanOrderId, bucket, filePayload.name, newFile.getUrl(), nowStr, customTitle]);
    }

    permanentlyDeleteDriveFile_(cleanOldId);
    clearStorageCacheMenu3_(session);

    const synced = collectOrderFilesFromDriveAndSheet_(orderFolder, cleanOrderId, detailSS);
    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOrderId, 'TIMPA DOKUMEN DRIVE', 'Mengganti file lama dengan "' + String(filePayload.name || '-') + '" pada bucket ' + bucket + '.');
    }
    return {
      success: true,
      message: 'Dokumen berhasil diperbarui (ditimpa).',
      uploads: synced.uploads,
      totalFiles: synced.totalFiles
    };
  });
}
