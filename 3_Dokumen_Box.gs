// =====================================================================
// FILE: 3_Dokumen_Box.gs (VERSI FINAL UPGRADE LENGKAP)
// =====================================================================
// =====================================================================
// FILE 1 (TAHAP 4 - UPGRADE C) : 3_Dokumen_Box.gs
// FUNGSI                       : Menu 3 (Order_Akad_Docs, Notary_Steps,
//                                Box Arsip) + Validasi RBAC & Log Staf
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
}

function saveDokumenBoxMenu3GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu3', 'canEdit');
  if (!payload || !payload.orderId) throw new Error('Order ID tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    setupSheetMenu3(detailSS);

    const orderId = String(payload.orderId);
    const nowDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0]) === orderId) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) throw new Error('Order ' + orderId + ' tidak ditemukan di database.');

    const prevInBox = Boolean(orderRows[foundRow - 1][14]);
    const prevBoxNo = String(orderRows[foundRow - 1][15] || '').trim();
    const inBox = Boolean(payload.inBox);
    const boxNumber = String(payload.boxNumber || '').trim();
    if (inBox !== prevInBox || boxNumber !== prevBoxNo) {
      assertStaffPermissionGAS(session, 'menu3', 'canManageBox');
    }
    sOrders.getRange(foundRow, 15, 1, 2).setValues([[inBox, boxNumber]]);
    sOrders.getRange(foundRow, 19).setValue(nowTs);

    const sAkad = detailSS.getSheetByName('Order_Akad_Docs');
    const akadRows = sAkad.getDataRange().getValues();
    const keptAkad = [akadRows[0]];
    for (let i = 1; i < akadRows.length; i++) {
      if (String(akadRows[i][1]) !== orderId) keptAkad.push(akadRows[i]);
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
    const keptSteps = [stepRows[0]];
    for (let i = 1; i < stepRows.length; i++) {
      if (String(stepRows[i][1]) !== orderId) keptSteps.push(stepRows[i]);
    }
    (payload.steps || []).forEach((st, idx) => {
      keptSteps.push([
        st.id || ('ST-' + Date.now() + '-' + idx), orderId, idx + 1,
        st.label || '', Boolean(st.done)
      ]);
    });
    sSteps.clearContents();
    if (keptSteps.length > 0) sSteps.getRange(1, 1, keptSteps.length, 5).setValues(keptSteps);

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

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    let folderId = '';
    let konsumenName = 'Konsumen';
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0]) === String(orderId)) {
        foundRow = i + 1;
        konsumenName = String(orderRows[i][1] || 'Konsumen');
        folderId = String(orderRows[i][16] || '');
        break;
      }
    }
    if (foundRow === -1) throw new Error('Order ' + orderId + ' tidak ditemukan.');

    let orderFolder = null;
    if (folderId) {
      try { orderFolder = DriveApp.getFolderById(folderId); } catch (e) { orderFolder = null; }
    }
    if (!orderFolder) {
      const berkasRoot = DriveApp.getFolderById(session.berkasFolderId);
      const tahun = String(new Date().getFullYear());
      const yearIt = berkasRoot.getFoldersByName(tahun);
      const yearFolder = yearIt.hasNext() ? yearIt.next() : berkasRoot.createFolder(tahun);
      const safeName = konsumenName.replace(/[\\/:*?"<>|]/g, '_');
      orderFolder = yearFolder.createFolder(orderId + ' - ' + safeName);
      sOrders.getRange(foundRow, 17).setValue(orderFolder.getId());
    }

    const normalized = filesList.map(f => ({
      bucket: bucket || f.bucket || 'konsumen',
      name: f.name,
      mimeType: f.mimeType,
      size: f.size,
      base64: f.base64
    }));
    uploadFilesToOrderFolderGAS(session, orderFolder, String(orderId), detailSS, normalized);

    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    }
    sLogs.appendRow([
      'LOG-' + Date.now(), String(orderId), nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      'Upload Lampiran Dokumen (Menu 3)',
      'Upload ' + normalized.length + ' file (' + normalized.map(x => x.name).join(', ') + ')'
    ]);

    return { success: true, message: normalized.length + ' file berhasil diupload ke Drive Order ' + orderId + '.' };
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

  const file = DriveApp.getFileById(String(fileId));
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
        fileId: String(fileId),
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
    fileId: String(fileId),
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
