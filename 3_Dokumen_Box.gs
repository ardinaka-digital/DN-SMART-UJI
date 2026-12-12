// =====================================================================
// FILE: 3_Dokumen_Box.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Menu 3 (Order_Akad_Docs, Notary_Steps, Box Arsip, Sinkronisasi
//         Drive Order, Preview & Download Watermark) + RBAC & Log Staf
// =====================================================================

function setupSheetMenu3(detailSS) {
  let sAkad = detailSS.getSheetByName('Order_Akad_Docs');
  if (!sAkad) sAkad = detailSS.insertSheet('Order_Akad_Docs');
  if (sAkad.getLastRow() === 0) {
    sAkad.getRange(1, 1, 1, 6).setValues([[
      'akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note'
    ]]);
    sAkad.setFrozenRows(1);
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
    sFiles.getRange(1, 1, 1, 6).setValues([[
      'file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at'
    ]]);
    sFiles.setFrozenRows(1);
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
        // Cek subfolder tahun (2024, 2025, 2026, dst)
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
 * (otomatis backfill file lama/manual Drive ke Order_Files agar selalu terbaca)
 */
function collectOrderFilesFromDriveAndSheet_(orderFolder, orderId, detailSS) {
  const cleanOrderId = String(orderId || '').trim();
  const uploads = { konsumen: [], perusahaan: [], agunan: [] };
  const seenIds = {};
  let sFiles = detailSS.getSheetByName('Order_Files');
  if (!sFiles) {
    sFiles = detailSS.insertSheet('Order_Files');
    sFiles.getRange(1, 1, 1, 6).setValues([['file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at']]);
    sFiles.setFrozenRows(1);
  }

  const fileRows = sFiles.getDataRange().getValues();
  for (let i = 1; i < fileRows.length; i++) {
    const r = fileRows[i];
    if (String(r[1] || '').trim() !== cleanOrderId) continue;
    const fId = String(r[0] || '').trim();
    if (!fId || seenIds[fId]) continue;
    let bucket = String(r[2] || 'konsumen').trim().toLowerCase();
    if (['konsumen', 'perusahaan', 'agunan'].indexOf(bucket) === -1) bucket = 'konsumen';
    seenIds[fId] = true;
    uploads[bucket].push({
      fileId: fId,
      bucket: bucket,
      name: String(r[3] || 'Dokumen'),
      url: String(r[4] || ('https://drive.google.com/file/d/' + fId + '/view')),
      uploadedAt: String(r[5] || '')
    });
  }

  let syncedCount = 0;
  if (orderFolder) {
    const subBucketMap = {
      '01_Konsumen_SPPK': 'konsumen',
      '02_Perusahaan_Mitra': 'perusahaan',
      '03_Sertifikat_Objek': 'agunan'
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
        uploadedAt: fDate
      });
      sFiles.appendRow([fId, cleanOrderId, bucketName, fName, fUrl, fDate]);
      syncedCount++;
    };

    // 1. File di root folder order
    const rootFiles = orderFolder.getFiles();
    while (rootFiles.hasNext()) {
      pushDriveFile(rootFiles.next(), 'konsumen');
    }

    // 2. File di subfolder order
    const subFolders = orderFolder.getFolders();
    while (subFolders.hasNext()) {
      const sf = subFolders.next();
      const sfName = sf.getName();
      const bucketName = subBucketMap[sfName] || (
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

  const totalFiles = uploads.konsumen.length + uploads.perusahaan.length + uploads.agunan.length;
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
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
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
      const akadHeader = akadRows.length ? akadRows[0] : ['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note'];
      const keptAkad = [akadHeader];
      for (let i = 1; i < akadRows.length; i++) {
        if (String(akadRows[i][1] || '').trim() !== orderId) keptAkad.push(akadRows[i]);
      }
      (payload.akadBroughtDocs || []).forEach((d, idx) => {
        keptAkad.push([
          d.id || ('AD-' + Date.now() + '-' + idx), orderId, d.name || '',
          d.status || 'di_mitra', d.updatedAt || nowDate, d.note || ''
        ]);
      });
      sAkad.clearContents();
      if (keptAkad.length > 0) sAkad.getRange(1, 1, keptAkad.length, 6).setValues(keptAkad);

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

    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    }
    const boxInfo = inBox ? ('Box: ' + (boxNumber || 'Terarsip')) : 'Belum masuk Box';
    sLogs.appendRow([
      'LOG-' + Date.now(), orderId, nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      'Update Dokumen & Box Arsip (Menu 3)',
      boxInfo + ' • ' + (payload.akadBroughtDocs || []).length + ' dok akad, ' + (payload.steps || []).filter(x => x.done).length + '/' + (payload.steps || []).length + ' langkah selesai.'
    ]);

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
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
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
      base64: f.base64
    }));
    uploadFilesToOrderFolderGAS(session, orderFolder, cleanOrderId, detailSS, normalized);

    const synced = collectOrderFilesFromDriveAndSheet_(orderFolder, cleanOrderId, detailSS);

    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    }
    sLogs.appendRow([
      'LOG-' + Date.now(), cleanOrderId, nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      'Upload Lampiran Dokumen (Menu 3)',
      'Upload ' + normalized.length + ' file (' + normalized.map(x => x.name).join(', ') + ')'
    ]);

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
 * Ambil file Drive untuk Preview Modal atau Download Ber-Watermark + Catat Log Download
 */
function getOrderFileForPreviewOrDownloadGAS(token, orderId, fileId, mode) {
  const session = getSessionFromToken(token);
  const isDownload = mode === 'download';
  assertStaffPermissionGAS(session, null, isDownload ? 'canDownloadFile' : 'canView');
  if (!fileId) throw new Error('File ID tidak valid.');

  const file = DriveApp.getFileById(String(fileId).trim());
  const origName = file.getName();
  let mimeType = file.getMimeType();
  const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
  const nowFileTag = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm');

  let blob = null;
  let finalName = origName;
  let convertedFromGoogle = false;

  if (mimeType && mimeType.indexOf('application/vnd.google-apps.') === 0) {
    blob = file.getAs('application/pdf');
    mimeType = 'application/pdf';
    finalName = origName.replace(/\.[^/.]+$/, '') + '.pdf';
    convertedFromGoogle = true;
  } else {
    const fileSize = file.getSize();
    if (fileSize > 12 * 1024 * 1024) {
      if (isDownload) {
        logDocumentDownloadGAS(session, orderId, origName, 'Download langsung via Drive (>12 MB)');
      }
      return {
        success: true,
        tooLargeForBase64: true,
        fileId: String(fileId).trim(),
        name: origName,
        mimeType: mimeType,
        url: file.getUrl(),
        downloadedBy: session.namaNotaris,
        downloadedAt: nowTs,
        fileTagDate: nowFileTag
      };
    }
    blob = file.getBlob();
  }

  if (isDownload) {
    logDocumentDownloadGAS(session, orderId, origName, 'Download ber-watermark oleh ' + session.namaNotaris);
  }

  return {
    success: true,
    tooLargeForBase64: false,
    fileId: String(fileId).trim(),
    name: finalName,
    originalName: origName,
    mimeType: mimeType,
    convertedFromGoogle: convertedFromGoogle,
    base64: Utilities.base64Encode(blob.getBytes()),
    url: file.getUrl(),
    downloadedBy: session.namaNotaris,
    downloadedUsername: session.username,
    downloadedAt: nowTs,
    fileTagDate: nowFileTag
  };
}

function logDocumentDownloadGAS(session, orderId, fileName, noteText) {
  try {
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    }
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    sLogs.appendRow([
      'LOG-' + Date.now(), String(orderId || '-'), nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      'Download Dokumen',
      'File: ' + fileName + ' • ' + noteText
    ]);
  } catch (e) {}
}
