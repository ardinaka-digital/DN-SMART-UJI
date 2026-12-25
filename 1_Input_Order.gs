// =====================================================================
// FILE: 1_Input_Order.gs (VERSI FINAL UPGRADE LENGKAP)
// FUNGSI: Menu 1 (Orders, Pending, Order_Files, Upload Drive) +
//         Load Data Workspace Awal + Validasi RBAC & Log Staf
// =====================================================================

function assertStaffPermissionGAS(session, menuKey, actionKey) {
  if (!session) throw new Error('Sesi tidak valid.');
  if (session.isOwner) return true;
  const p = session.permissions || {};
  if (menuKey && p.menus && p.menus[menuKey] === false) {
    throw new Error('Akses menu ini tidak diizinkan untuk akun Anda.');
  }
  if (actionKey && p.actions && !p.actions[actionKey]) {
    throw new Error('Anda tidak memiliki izin (' + actionKey + '). Hubungi Owner Notaris.');
  }
  return true;
}

function formatCellStringMenu1_(val, tz, fmt) {
  if (val === null || val === undefined) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz || Session.getScriptTimeZone(), fmt || 'yyyy-MM-dd');
  }
  return String(val);
}

function setupSheetMenu1(masterSS, detailSS) {
  let sOrders = masterSS.getSheetByName('Orders');
  if (!sOrders) {
    sOrders = masterSS.getSheets()[0];
    sOrders.setName('Orders');
  }
  if (sOrders.getLastRow() === 0) {
    sOrders.getRange(1, 1, 1, 22).setValues([[
      'order_id', 'konsumen', 'kategori_tipe', 'bank_nama', 'bank_cabang', 'bank_kacab',
      'kategori_nama', 'jenis_akta', 'tgl_akad', 'no_akad', 'no_shgb', 'tgl_selesai',
      'tgl_akta', 'no_akta', 'in_box', 'box_number', 'drive_folder_id', 'created_at', 'updated_at',
      'group_id', 'group_name', 'group_note'
    ]]);
    sOrders.setFrozenRows(1);
  } else if (sOrders.getLastColumn() < 22) {
    const gHdrs = ['group_id', 'group_name', 'group_note'];
    for (let c = Math.max(19, sOrders.getLastColumn()); c < 22; c++) {
      sOrders.getRange(1, c + 1).setValue(gHdrs[c - 19]);
    }
  }

  let sPending = masterSS.getSheetByName('Pending_Orders');
  if (!sPending) sPending = masterSS.insertSheet('Pending_Orders');
  if (sPending.getLastRow() === 0) {
    sPending.getRange(1, 1, 1, 6).setValues([[
      'pending_id', 'konsumen', 'kategori_nama', 'payload_json', 'drive_folder_id', 'saved_at'
    ]]);
    sPending.setFrozenRows(1);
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

function getInitialWorkspaceData(token) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, null, 'canView');

  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const detailSS = SpreadsheetApp.openById(session.dbDetailId);
  setupSheetMenu1(masterSS, detailSS);

  const tz = Session.getScriptTimeZone();
  const orderRows = masterSS.getSheetByName('Orders').getDataRange().getValues();
  const pendingRows = masterSS.getSheetByName('Pending_Orders').getDataRange().getValues();
  const fileRows = detailSS.getSheetByName('Order_Files').getDataRange().getValues();

  const scopeRows = detailSS.getSheetByName('Order_Scopes') ? detailSS.getSheetByName('Order_Scopes').getDataRange().getValues() : [];
  const docNotaryRows = detailSS.getSheetByName('Order_Docs_Notary') ? detailSS.getSheetByName('Order_Docs_Notary').getDataRange().getValues() : [];
  const akadDocRows = detailSS.getSheetByName('Order_Akad_Docs') ? detailSS.getSheetByName('Order_Akad_Docs').getDataRange().getValues() : [];
  const stepRows = detailSS.getSheetByName('Notary_Steps') ? detailSS.getSheetByName('Notary_Steps').getDataRange().getValues() : [];

  const ordersMap = {};
  const ordersList = [];

  for (let i = 1; i < orderRows.length; i++) {
    const r = orderRows[i];
    const cleanId = String(r[0] || '').trim();
    if (!cleanId) continue;
    const obj = {
      id: cleanId,
      konsumen: String(r[1] || ''),
      kategoriTipe: String(r[2] || ''),
      bankNama: String(r[3] || ''),
      bankCabang: String(r[4] || ''),
      bankKacab: String(r[5] || ''),
      kategoriNama: String(r[6] || ''),
      jenisAkta: String(r[7] || ''),
      tglAkad: formatCellStringMenu1_(r[8], tz, 'yyyy-MM-dd'),
      noAkad: String(r[9] || ''),
      noShgb: String(r[10] || ''),
      tglSelesai: formatCellStringMenu1_(r[11], tz, 'yyyy-MM-dd'),
      tglAkta: formatCellStringMenu1_(r[12], tz, 'yyyy-MM-dd'),
      noAkta: String(r[13] || ''),
      notaryProgress: { inBox: r[14] === true || r[14] === 'TRUE', boxNumber: String(r[15] || ''), steps: [] },
      driveFolderId: String(r[16] || '').trim(),
      createdAt: formatCellStringMenu1_(r[17], tz, 'yyyy-MM-dd'),
      groupId: String(r[19] || '').trim(),
      groupName: String(r[20] || '').trim(),
      groupNote: String(r[21] || '').trim(),
      scopes: [],
      submittedDocsToNotary: [],
      akadBroughtDocs: [],
      uploads: { konsumen: [], perusahaan: [], agunan: [], lainnya: [], tanda_terima: [] },
      activityLogs: []
    };
    ordersMap[obj.id] = obj;
    ordersList.push(obj);
  }

  for (let i = 1; i < scopeRows.length; i++) {
    const r = scopeRows[i];
    const ord = ordersMap[String(r[1] || '').trim()];
    if (ord) {
      ord.scopes.push({
        id: String(r[0] || ''), category: String(r[2] || ''), name: String(r[3] || ''), cost: Number(r[4]) || 0,
        status: String(r[5] || 'belum'), isPaid: r[6] === true || r[6] === 'TRUE',
        paidAt: (r[7] instanceof Date ? Utilities.formatDate(r[7], tz, 'yyyy-MM-dd') : String(r[7] || '').trim()), processNote: r[5] === 'proses' ? String(r[8] || '') : '',
        issueNote: r[5] === 'kendala' ? String(r[8] || '') : '',
        picStaffId: String(r[9] || ''),
        picName: String(r[10] || ''),
        commentCount: Number(r[11] || 0),
        regType: String(r[12] || ''),
        aktaType: String(r[13] || ''),
        objekNote: String(r[14] || ''),
        regNumber: (r[15] !== '' && r[15] !== null && r[15] !== undefined) ? String(r[15]) : '',
        regPeriod: (typeof normalizePeriodCell_ === 'function' ? normalizePeriodCell_(r[16], String(r[12] || ''), tz) : String(r[16] || '')),
        repertoriumNo: (r[17] !== '' && r[17] !== null && r[17] !== undefined) ? String(r[17]) : ''
      });
    }
  }

  for (let i = 1; i < docNotaryRows.length; i++) {
    const r = docNotaryRows[i];
    const ord = ordersMap[String(r[1] || '').trim()];
    if (ord) ord.submittedDocsToNotary.push({ id: String(r[0] || ''), name: String(r[2] || ''), type: String(r[3] || ''), otherText: String(r[4] || ''), asliStatus: String(r[5] || '') });
  }

  for (let i = 1; i < akadDocRows.length; i++) {
    const r = akadDocRows[i];
    const ord = ordersMap[String(r[1] || '').trim()];
    if (ord) ord.akadBroughtDocs.push({
      id: String(r[0] || ''),
      name: String(r[2] || ''),
      status: String(r[3] || 'di_mitra'),
      updatedAt: formatCellStringMenu1_(r[4], tz, 'yyyy-MM-dd'),
      note: String(r[5] || ''),
      fisikStatus: String(r[6] || 'belum'),
      docType: String(r[7] || 'awal'),
      refNumber: String(r[8] || '')
    });
  }

  for (let i = 1; i < stepRows.length; i++) {
    const r = stepRows[i];
    const ord = ordersMap[String(r[1] || '').trim()];
    if (ord) ord.notaryProgress.steps.push({ id: String(r[0] || ''), label: String(r[3] || ''), done: r[4] === true || r[4] === 'TRUE', scopeId: String(r[5] || '') });
  }

  const pendingUploadsMap = {};
  const seenFileIdsByOrder = {};
  for (let i = 1; i < fileRows.length; i++) {
    const r = fileRows[i];
    const fileId = String(r[0] || '').trim();
    const targetId = String(r[1] || '').trim();
    if (!fileId || !targetId) continue;

    if (!seenFileIdsByOrder[targetId]) seenFileIdsByOrder[targetId] = {};
    if (seenFileIdsByOrder[targetId][fileId]) continue;
    seenFileIdsByOrder[targetId][fileId] = true;

    let bucket = String(r[2] || 'konsumen').trim().toLowerCase();
    if (['konsumen', 'perusahaan', 'agunan', 'lainnya', 'tanda_terima'].indexOf(bucket) === -1) bucket = 'konsumen';
    const fileObj = {
      fileId: fileId,
      bucket: bucket,
      name: String(r[3] || 'Dokumen'),
      url: String(r[4] || ('https://drive.google.com/file/d/' + fileId + '/view')),
      uploadedAt: formatCellStringMenu1_(r[5], tz, 'yyyy-MM-dd HH:mm'),
      customTitle: String(r[6] || '')
    };
    const ord = ordersMap[targetId];
    if (ord && ord.uploads[bucket]) {
      ord.uploads[bucket].push(fileObj);
    } else if (targetId.indexOf('PND-') === 0) {
      if (!pendingUploadsMap[targetId]) pendingUploadsMap[targetId] = { konsumen: [], perusahaan: [], agunan: [], lainnya: [], tanda_terima: [] };
      if (pendingUploadsMap[targetId][bucket]) pendingUploadsMap[targetId][bucket].push(fileObj);
    }
  }

  const pendingList = [];
  for (let i = 1; i < pendingRows.length; i++) {
    const r = pendingRows[i];
    const pId = String(r[0] || '').trim();
    if (!pId) continue;
    try {
      const parsed = JSON.parse(String(r[3]));
      parsed.id = pId;
      parsed.driveFolderId = String(r[4] || '').trim();
      parsed.savedAt = formatCellStringMenu1_(r[5], tz, 'dd MMM yyyy, HH:mm');
      parsed.uploads = pendingUploadsMap[parsed.id] || { konsumen: [], perusahaan: [], agunan: [], lainnya: [], tanda_terima: [] };
      pendingList.push(parsed);
    } catch (e) {}
  }

  let usedBytes = 0;
  const quotaLimitMb = Number(session.quotaLimitMb) || 1024;
  try {
    const cacheKey = 'DN_STORAGE_' + String(session.rootFolderId || '');
    const cachedBytes = CacheService.getScriptCache().get(cacheKey);
    if (cachedBytes !== null && cachedBytes !== undefined) {
      usedBytes = Number(cachedBytes) || 0;
    } else if (session.rootFolderId && typeof hitungUkuranFolderBytes === 'function') {
      usedBytes = hitungUkuranFolderBytes(DriveApp.getFolderById(session.rootFolderId));
      CacheService.getScriptCache().put(cacheKey, String(usedBytes), 300);
    }
  } catch (e) { usedBytes = 0; }
  const usedMb = Number((usedBytes / (1024 * 1024)).toFixed(2));
  const usagePct = quotaLimitMb > 0 ? Math.min(100, Math.round((usedMb / quotaLimitMb) * 100)) : 0;

  const m1PicDefaults = [];
  const sPicDefInit = masterSS.getSheetByName('Pic_Defaults');
  if (sPicDefInit && sPicDefInit.getLastRow() > 1) {
    const pdRows = sPicDefInit.getDataRange().getValues();
    for (let i = 1; i < pdRows.length; i++) {
      m1PicDefaults.push({
        category: String(pdRows[i][1] || ''),
        scopeName: String(pdRows[i][2] || ''),
        picStaffId: String(pdRows[i][3] || ''),
        picName: String(pdRows[i][4] || '')
      });
    }
  }
  const m1StaffPics = [];
  const sStaffInit = masterSS.getSheetByName('Staff_Users');
  if (sStaffInit && sStaffInit.getLastRow() > 1) {
    const stRows = sStaffInit.getDataRange().getValues();
    for (let i = 1; i < stRows.length; i++) {
      if (String(stRows[i][5] || 'AKTIF').toUpperCase() === 'AKTIF') {
        m1StaffPics.push({ staffId: String(stRows[i][0] || ''), nama: String(stRows[i][1] || '') });
      }
    }
  }
  const reportPpatMap = {};
  const sRepPpat = detailSS.getSheetByName('Report_PPAT_Data');
  if (sRepPpat && sRepPpat.getLastRow() > 1) {
    const pr = sRepPpat.getDataRange().getValues();
    for (let i = 1; i < pr.length; i++) {
      const sid = String(pr[i][1] || '').trim();
      if (!sid) continue;
      reportPpatMap[sid] = {
        reportId: String(pr[i][0] || ''), scopeId: sid, orderId: String(pr[i][2] || ''), periode: String(pr[i][3] || ''), noUrut: String(pr[i][4] || ''),
        noAkta: String(pr[i][5] || ''), tglAkta: formatCellStringMenu1_(pr[i][6], tz, 'yyyy-MM-dd'), bentukPerbuatan: String(pr[i][7] || ''),
        pihakMengalihkan: String(pr[i][8] || ''), pihakMenerima: String(pr[i][9] || ''), jenisNomorHak: String(pr[i][10] || ''),
        letakTanah: String(pr[i][11] || ''), luasTanah: String(pr[i][12] || ''), luasBangunan: String(pr[i][13] || ''),
        nilaiTransaksi: String(pr[i][14] || ''), nopSppt: String(pr[i][15] || ''), njop: String(pr[i][16] || ''),
        tglSsb: formatCellStringMenu1_(pr[i][17], tz, 'yyyy-MM-dd'), nilaiSsb: String(pr[i][18] || ''), updatedAt: String(pr[i][19] || '')
      };
    }
  }
  const reportNotMap = {};
  const sRepNot = detailSS.getSheetByName('Report_Notaris_Data');
  if (sRepNot && sRepNot.getLastRow() > 1) {
    const nr = sRepNot.getDataRange().getValues();
    for (let i = 1; i < nr.length; i++) {
      const sid = String(nr[i][1] || '').trim();
      if (!sid) continue;
      reportNotMap[sid] = {
        reportId: String(nr[i][0] || ''), scopeId: sid, orderId: String(nr[i][2] || ''), periode: String(nr[i][3] || ''), noUrut: String(nr[i][4] || ''),
        noRepertorium: String(nr[i][5] || ''), tglAkta: formatCellStringMenu1_(nr[i][6], tz, 'yyyy-MM-dd'), sifatAkta: String(nr[i][7] || ''),
        namaPenghadap: String(nr[i][8] || ''), jenisDokumen: String(nr[i][9] || ''), nilaiBiaya: String(nr[i][10] || ''),
        statusLapor: String(nr[i][11] || 'Belum'), keterangan: String(nr[i][12] || ''), updatedAt: String(nr[i][13] || '')
      };
    }
  }
  return {
    picDefaults: m1PicDefaults,
    staffPics: m1StaffPics,
    orders: ordersList.reverse(),
    pendingOrders: pendingList.reverse(),
    reportPpatMap: reportPpatMap,
    reportNotMap: reportNotMap,
    storageInfo: { usedBytes: usedBytes, usedMb: usedMb, quotaLimitMb: quotaLimitMb, usagePct: usagePct }
  };
}

function uploadFilesToOrderFolderGAS(session, targetFolder, orderId, detailSS, filesList) {
  if (!filesList || !filesList.length) return;
  let totalNewBytes = 0;
  filesList.forEach(f => { totalNewBytes += Number(f.size) || 0; });
  if (typeof cekKuotaNotarisAman === 'function') cekKuotaNotarisAman(session, totalNewBytes);

  const subNames = {
    konsumen: '01_Konsumen_SPPK',
    perusahaan: '02_Perusahaan_Mitra',
    agunan: '03_Sertifikat_Objek',
    lainnya: '04_Lampiran_Lainnya',
    tanda_terima: '05_Tanda_Terima_Balik'
  };

  const subFolders = {};
  Object.keys(subNames).forEach(bucket => {
    const it = targetFolder.getFoldersByName(subNames[bucket]);
    subFolders[bucket] = it.hasNext() ? it.next() : targetFolder.createFolder(subNames[bucket]);
  });

  let sFiles = detailSS.getSheetByName('Order_Files');
  if (!sFiles) {
    sFiles = detailSS.insertSheet('Order_Files');
    sFiles.getRange(1, 1, 1, 7).setValues([['file_id', 'order_id', 'bucket', 'file_name', 'file_url', 'uploaded_at', 'custom_title']]);
    sFiles.setFrozenRows(1);
  } else if (sFiles.getLastColumn() < 7) {
    sFiles.getRange(1, 7).setValue('custom_title');
  }
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

  filesList.forEach(f => {
    const decoded = Utilities.base64Decode(f.base64);
    const customTitle = String(f.customTitle || '').trim();
    const saveName = f.name;
    const blob = Utilities.newBlob(decoded, f.mimeType || 'application/octet-stream', saveName);
    const folderDest = subFolders[f.bucket] || subFolders.konsumen;
    const savedFile = folderDest.createFile(blob);
    sFiles.appendRow([savedFile.getId(), String(orderId).trim(), f.bucket, saveName, savedFile.getUrl(), nowStr, customTitle]);
  });
  invalidateStorageCache_(session);
}

function savePendingOrderGAS(token, payload, filesList) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canEdit');
  if (filesList && filesList.length) assertStaffPermissionGAS(session, 'menu1', 'canUploadFile');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu1(masterSS, detailSS);

    const pendingId = payload.editingPendingId || ('PND-' + Math.floor(10000 + Math.random() * 90000));
    const pendingRoot = DriveApp.getFolderById(session.pendingFolderId);
    const safeName = String(payload.konsumen || 'Draft').replace(/[\\/:*?"<>|]/g, '_');

    let draftFolder;
    if (payload.driveFolderId) {
      try { draftFolder = DriveApp.getFolderById(payload.driveFolderId); } catch (e) {}
    }
    if (!draftFolder) draftFolder = pendingRoot.createFolder(pendingId + ' - ' + safeName);

    uploadFilesToOrderFolderGAS(session, draftFolder, pendingId, detailSS, filesList);

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    const sPending = masterSS.getSheetByName('Pending_Orders');
    const rows = sPending.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === String(pendingId).trim()) { rowIdx = i + 1; break; }
    }

    const rowData = [pendingId, payload.konsumen, payload.kategoriNama, JSON.stringify(payload), draftFolder.getId(), nowStr];
    if (rowIdx > 0) sPending.getRange(rowIdx, 1, 1, 6).setValues([rowData]);
    else sPending.appendRow(rowData);

    return { success: true, pendingId: pendingId, message: 'Draft berhasil disimpan ke Pending.' };
  });
}

function submitFinalOrderGAS(token, payload, filesList) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', payload && payload.editingPendingId ? 'canFinalizePending' : 'canEdit');
  if (filesList && filesList.length) assertStaffPermissionGAS(session, 'menu1', 'canUploadFile');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    setupSheetMenu1(masterSS, detailSS);

    const orderId = 'ORD-' + Math.floor(10000 + Math.random() * 90000);
    const tahun = String(new Date().getFullYear());
    const berkasRoot = DriveApp.getFolderById(session.berkasFolderId);
    const yearIt = berkasRoot.getFoldersByName(tahun);
    const yearFolder = yearIt.hasNext() ? yearIt.next() : berkasRoot.createFolder(tahun);
    const safeName = String(payload.konsumen || 'Konsumen').replace(/[\\/:*?"<>|]/g, '_');

    let orderFolder = null;
    if (payload.driveFolderId) {
      try {
        orderFolder = DriveApp.getFolderById(payload.driveFolderId);
        orderFolder.moveTo(yearFolder);
        orderFolder.setName(orderId + ' - ' + safeName);
      } catch (e) { orderFolder = null; }
    }
    if (!orderFolder) orderFolder = yearFolder.createFolder(orderId + ' - ' + safeName);

    uploadFilesToOrderFolderGAS(session, orderFolder, orderId, detailSS, filesList);

    const nowDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');

    masterSS.getSheetByName('Orders').appendRow([
      orderId, payload.konsumen, payload.kategoriNama ? payload.kategoriTipe : (payload.kategoriTipe || ''), payload.bankNama, payload.bankCabang,
      payload.bankKacab, payload.kategoriNama, payload.jenisAkta, payload.tglAkad, payload.noAkad,
      payload.noShgb, payload.tglSelesai, payload.tglAkta, payload.noAkta, false, '',
      orderFolder.getId(), nowDate, nowTs
    ]);

    const sScopes = ensureOrderScopesRegisterCols_(detailSS);
    const curPeriod = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM');
    const allocatedRegs = [];
    const picAssigned = [];
    const scopeRowsToWrite = (payload.selectedScopes || []).map((sc, idx) => {
      const sid = 'SC-' + Date.now() + '-' + idx;
      const picId = String(sc.picStaffId || '').trim();
      const picNm = String(sc.picName || '').trim();
      const rTypeRaw = String(sc.regType || '').trim().toUpperCase();
      const autoPpat = /\b(ajb|skmht|apht|aphb|hibah|waris|tukar)\b/i.test(String(sc.name || ''));
      const rType = (rTypeRaw === 'PPAT' || rTypeRaw === 'NOTARIS' || rTypeRaw === 'PERIZINAN') ? rTypeRaw : (autoPpat ? 'PPAT' : 'NOTARIS');
      const aType = String(sc.aktaType || sc.name || 'UMUM').trim().toUpperCase();
      const objNote = String(sc.objekNote || '').trim();
      const tzAlloc = Session.getScriptTimeZone() || 'Asia/Jakarta';
      const period = (typeof resolveRegisterPeriod_ === 'function')
        ? resolveRegisterPeriod_(rType, '', tzAlloc)
        : (rType === 'PPAT' ? curPeriod.slice(0, 4) : (rType === 'NOTARIS' ? curPeriod : 'NONE'));
      let regNum = '';
      let regPer = period;
      let repNum = '';
      if (rType !== 'PERIZINAN' && typeof getNextRegisterNumber_ === 'function') {
        const regRes = getNextRegisterNumber_(masterSS, rType, 'ALL', period);
        regNum = regRes.number;
        regPer = regRes.period;
        const repTypeKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
        const repRes = getNextRegisterNumber_(masterSS, repTypeKey, 'ALL', 'ALL');
        repNum = repRes.number;
        const fmtNo = (typeof formatRegisterNumber_ === 'function') ? formatRegisterNumber_(rType, regNum, regPer) : String(regNum);
        allocatedRegs.push(aType + ' [' + rType + ' ' + fmtNo + ' | Rep ' + (rType === 'PPAT' ? 'PPAT' : 'Notaril') + ' #' + repNum + ']');
      }
      if (picNm) picAssigned.push(sc.name + ' → ' + picNm);
      const safeRegPer = (regPer && /^\d{4}-\d{2}$/.test(String(regPer))) ? ("'" + regPer) : regPer;
      return [
        sid, orderId, sc.category || 'Umum', sc.name || '-', Number(sc.cost) || 0,
        'belum', false, '', '', picId, picNm, 0, rType, aType, objNote, regNum, safeRegPer, repNum
      ];
    });
    if (scopeRowsToWrite.length > 0) {
      const startRowSc = sScopes.getLastRow() + 1;
      sScopes.getRange(startRowSc, 1, scopeRowsToWrite.length, 18).setValues(scopeRowsToWrite);
      sScopes.getRange(startRowSc, 17, scopeRowsToWrite.length, 1).setNumberFormat('@');
    }

    let sAkad = detailSS.getSheetByName('Order_Akad_Docs') || detailSS.insertSheet('Order_Akad_Docs');
    if (sAkad.getLastRow() === 0) {
      sAkad.appendRow(['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number']);
      sAkad.setFrozenRows(1);
    } else if (sAkad.getLastColumn() < 9) {
      sAkad.getRange(1, 7, 1, 3).setValues([['fisik_status', 'doc_type', 'ref_number']]);
    }
    (payload.akadBroughtDocs || []).forEach((docName, idx) => {
      sAkad.appendRow(['AD-' + Date.now() + '-' + idx, orderId, docName, 'di_mitra', nowDate, 'Dibawa saat akad.', 'belum', 'awal', '']);
    });

    let sLogs = logsSS.getSheetByName('Activity_Logs') || logsSS.getSheets()[0].setName('Activity_Logs');
    if (sLogs.getLastRow() === 0) sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    sLogs.appendRow(['LOG-' + Date.now(), orderId, nowTs, session.namaNotaris + ' (@' + session.username + ')', 'Order Baru Dibuat & Submit OK', 'Folder Drive & Sheet siap.']);

    if (payload.editingPendingId) {
      const sFilesMig = detailSS.getSheetByName('Order_Files');
      if (sFilesMig && sFilesMig.getLastRow() > 1) {
        const fRows = sFilesMig.getDataRange().getValues();
        for (let i = 1; i < fRows.length; i++) {
          if (String(fRows[i][1] || '').trim() === String(payload.editingPendingId).trim()) {
            sFilesMig.getRange(i + 1, 2).setValue(orderId);
          }
        }
      }
      const sPending = masterSS.getSheetByName('Pending_Orders');
      const pRows = sPending.getDataRange().getValues();
      for (let i = 1; i < pRows.length; i++) {
        if (String(pRows[i][0] || '').trim() === String(payload.editingPendingId).trim()) { sPending.deleteRow(i + 1); break; }
      }
    }

    if (allocatedRegs.length && typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, orderId, 'ALOKASI NOMOR REGISTER', allocatedRegs.join(', '));
    }
    if (picAssigned.length && typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, orderId, 'PERUBAHAN PIC', picAssigned.join(' | '));
    }
    const regMsg = allocatedRegs.length ? (' Register: ' + allocatedRegs.join(', ') + '.') : '';
    return { success: true, orderId: orderId, allocatedRegisters: allocatedRegs, message: 'Order ' + orderId + ' berhasil disimpan!' + regMsg };
  });
}

function deletePendingOrderGAS(token, pendingId) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canDeletePermanent');

  return runWithLock(function() {
    const sPending = SpreadsheetApp.openById(session.dbMasterId).getSheetByName('Pending_Orders');
    const rows = sPending.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === String(pendingId).trim()) {
        sPending.deleteRow(i + 1);
        break;
      }
    }
    return { success: true };
  });
}

/**
 * Pastikan Order_Scopes punya kolom register di sebelah kanan (tanpa mengganggu kolom 1-9).
 * Kolom 10-14: reg_type, akta_type, objek_note, reg_number, reg_period
 */
function ensureOrderScopesRegisterCols_(detailSS) {
  let sScopes = detailSS.getSheetByName('Order_Scopes');
  if (!sScopes) {
    sScopes = detailSS.insertSheet('Order_Scopes');
    sScopes.getRange(1, 1, 1, 17).setValues([[
      'scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note',
      'pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period'
    ]]);
    sScopes.setFrozenRows(1);
    return sScopes;
  }
  if (sScopes.getLastRow() === 0) {
    sScopes.getRange(1, 1, 1, 17).setValues([[
      'scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note',
      'pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period'
    ]]);
    sScopes.setFrozenRows(1);
    return sScopes;
  }
  const extra17 = ['pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period', 'repertorium_no'];
  if (sScopes.getLastColumn() < 18) {
    for (let c = Math.max(9, sScopes.getLastColumn()); c < 18; c++) {
      sScopes.getRange(1, c + 1).setValue(extra17[c - 9]);
    }
  }
  return sScopes;
}

/**
 * Mengalokasikan nomor register otomatis per baris akta/pekerjaan (multi-agunan supported)
 * di dalam runWithLock() + mencatat riwayatnya ke Activity_Logs.
 */
function allocateRegisterNumbersForOrderGAS(token, orderId, scopeItems) {
  const session = getSessionFromToken(token);
  const cleanOid = String(orderId || '').trim();
  if (!cleanOid) throw new Error('Order ID tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const sScopes = ensureOrderScopesRegisterCols_(detailSS);
    if (!sScopes || sScopes.getLastRow() <= 1) throw new Error('Order_Scopes belum memiliki data.');

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const curPeriod = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
    const overrideMap = {};
    (Array.isArray(scopeItems) ? scopeItems : []).forEach(function(it) {
      if (it && it.scopeId) overrideMap[String(it.scopeId).trim()] = it;
    });

    const rows = sScopes.getRange(1, 1, sScopes.getLastRow(), 17).getValues();
    const allocated = [];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1] || '').trim() !== cleanOid) continue;
      const sid = String(rows[i][0] || '').trim();
      const ov = overrideMap[sid] || {};
      const existingNum = Number(rows[i][15] || 0);
      if (existingNum > 0) {
        allocated.push({
          scopeId: sid,
          name: String(rows[i][2] || ''),
          regType: String(rows[i][12] || ''),
          aktaType: String(rows[i][16] || ''),
          objekNote: String(rows[i][14] || ''),
          regNumber: existingNum,
          regPeriod: String(rows[i][16] || '')
        });
        continue;
      }
      const rType = String(ov.regType || rows[i][12] || 'NOTARIS').trim().toUpperCase();
      const aType = String(ov.aktaType || rows[i][16] || rows[i][2] || 'UMUM').trim().toUpperCase();
      const objNote = String(ov.objekNote !== undefined ? ov.objekNote : (rows[i][14] || '')).trim();
      const period = ov.regPeriod || (rType === 'PPAT' ? curPeriod : 'ALL');

      const res = getNextRegisterNumber_(masterSS, rType, aType, period);
      sScopes.getRange(i + 1, 13, 1, 5).setValues([[res.regType, res.aktaType, objNote, res.number, res.period]]);
      allocated.push({
        scopeId: sid,
        name: String(rows[i][2] || ''),
        regType: res.regType,
        aktaType: res.aktaType,
        objekNote: objNote,
        regNumber: res.number,
        regPeriod: res.period,
        recycled: res.recycled
      });
    }

    if (allocated.length && typeof appendActivityLog_ === 'function') {
      const summary = allocated.map(function(a) {
        return a.aktaType + ' [' + a.regType + ' #' + a.regNumber + ']';
      }).join(', ');
      appendActivityLog_(session, cleanOid, 'ALOKASI NOMOR REGISTER', summary);
    }
    return { success: true, allocated: allocated, message: allocated.length + ' nomor register berhasil dialokasikan.' };
  });
}


function ensureOrdersGroupCols_(masterSS) {
  const sOrders = masterSS.getSheetByName('Orders');
  if (sOrders && sOrders.getLastColumn() < 22) {
    const gHdrs = ['group_id', 'group_name', 'group_note'];
    for (let c = Math.max(19, sOrders.getLastColumn()); c < 22; c++) {
      sOrders.getRange(1, c + 1).setValue(gHdrs[c - 19]);
    }
  }
  return sOrders;
}

function getOrCreateGroupFolder_(parentFolder, groupId, groupName) {
  const safeGName = String(groupName || 'Grup Upload Massal').replace(/[\\/:*?"<>|]/g, '_');
  const fullName = '[' + groupId + '] ' + safeGName;
  const it = parentFolder.getFoldersByName(fullName);
  return it.hasNext() ? it.next() : parentFolder.createFolder(fullName);
}

/**
 * URUTAN 8E: Preview estimasi nomor register resmi (PPAT / NOTARIL / Rep PPAT / Rep Notaril)
 * untuk seluruh grup Upload Massal sebelum disimpan (tanpa mengubah counter).
 */
function previewBulkRegisterNumbersGAS(token, groupItems) {
  const session = getSessionFromToken(token);
  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const simState = {};
  const list = Array.isArray(groupItems) ? groupItems : [];

  const result = list.map(function(item) {
    const scopes = Array.isArray(item && item.selectedScopes) ? item.selectedScopes : [];
    const regs = scopes.map(function(sc) {
      const rTypeRaw = String((sc && sc.regType) || '').trim().toUpperCase();
      const autoPpat = /\b(ajb|skmht|apht|aphb|hibah|waris|tukar)\b/i.test(String((sc && sc.name) || ''));
      const rType = (rTypeRaw === 'PPAT' || rTypeRaw === 'NOTARIS' || rTypeRaw === 'PERIZINAN') ? rTypeRaw : (autoPpat ? 'PPAT' : 'NOTARIS');
      if (rType === 'PERIZINAN' || typeof peekNextRegisterNumber_ !== 'function') {
        return { regType: rType, label: 'Tanpa Nomor Register' };
      }
      const rPer = (typeof resolveRegisterPeriod_ === 'function')
        ? resolveRegisterPeriod_(rType, '', tz)
        : (rType === 'PPAT' ? Utilities.formatDate(new Date(), tz, 'yyyy') : Utilities.formatDate(new Date(), tz, 'yyyy-MM'));
      const est = peekNextRegisterNumber_(masterSS, rType, 'ALL', rPer, simState);
      const repKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
      const estRep = peekNextRegisterNumber_(masterSS, repKey, 'ALL', 'ALL', simState);
      const fmtNo = (typeof formatRegisterNumber_ === 'function')
        ? formatRegisterNumber_(rType, est.number, est.period)
        : String(est.number);
      const bookLbl = rType === 'PPAT' ? 'PPAT' : 'NOTARIL';
      const repLbl = rType === 'PPAT' ? 'Rep PPAT' : 'Rep Notaril';
      return {
        regType: rType,
        regFormatted: fmtNo,
        repNo: estRep.number,
        recycled: !!est.recycled,
        label: bookLbl + ': ' + fmtNo + ' | ' + repLbl + ' #' + estRep.number + (est.recycled ? ' ♻' : '')
      };
    });
    return { regs: regs };
  });
  return { success: true, items: result };
}

/**
 * URUTAN 8C/8E: Submit Massal Order ke Monitor (batch cepat, Folder Grup Drive,
 * anti-duplikat saat berasal dari Edit Grup Pending, & 4 buku register resmi).
 */
function submitBulkOrdersGAS(token, ordersList, groupMeta) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canEdit');
  if (!Array.isArray(ordersList) || ordersList.length === 0) {
    throw new Error('Daftar order massal kosong.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    setupSheetMenu1(masterSS, detailSS);

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const nowDate = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const nowTs = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm');
    const yearStr = Utilities.formatDate(new Date(), tz, 'yyyy');
    const dStamp = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    const berkasRoot = DriveApp.getFolderById(session.berkasFolderId || session.rootFolderId);

    const yfIt = berkasRoot.getFoldersByName(yearStr);
    const yearFolder = yfIt.hasNext() ? yfIt.next() : berkasRoot.createFolder(yearStr);

    const gm = groupMeta || {};
    const groupId = String(gm.groupId || ('GRP-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 8999))).trim();
    const groupName = String(gm.groupName || ('Grup Upload Massal ' + dStamp)).trim();
    const groupNote = 'Asal: ' + groupName;
    const groupFolder = getOrCreateGroupFolder_(yearFolder, groupId, groupName);

    const sOrders = ensureOrdersGroupCols_(masterSS);
    const sScopes = ensureOrderScopesRegisterCols_(detailSS);
    const sPending = masterSS.getSheetByName('Pending_Orders');
    const sFilesMig = detailSS.getSheetByName('Order_Files');

    let sAkad = detailSS.getSheetByName('Order_Akad_Docs') || detailSS.insertSheet('Order_Akad_Docs');
    if (sAkad.getLastRow() === 0) {
      sAkad.appendRow(['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number']);
      sAkad.setFrozenRows(1);
    } else if (sAkad.getLastColumn() < 9) {
      sAkad.getRange(1, 7, 1, 3).setValues([['fisik_status', 'doc_type', 'ref_number']]);
    }
    let sLogs = logsSS.getSheetByName('Activity_Logs') || logsSS.getSheets()[0].setName('Activity_Logs');
    if (sLogs.getLastRow() === 0) sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);

    const orderBatch = [];
    const scopeBatch = [];
    const akadBatch = [];
    const logBatch = [];
    const createdIds = [];
    const pidToOid = {};
    const pendingIdsToDelete = {};
    (Array.isArray(gm.removedPendingIds) ? gm.removedPendingIds : []).forEach(function(id) {
      if (id) pendingIdsToDelete[String(id).trim()] = true;
    });

    const actorLabel = (session.nama || session.namaNotaris || session.username) + ' (@' + session.username + ')';

    for (let oi = 0; oi < ordersList.length; oi++) {
      const payload = ordersList[oi] || {};
      const konsumen = String(payload.konsumen || '').trim();
      if (!konsumen) continue;

      const orderId = 'ORD-' + Math.floor(10000 + Math.random() * 89999) + (oi > 0 ? oi : '');
      const safeName = konsumen.replace(/[\\/:*?"<>|]/g, '_');

      let orderFolder = null;
      const existingFolderId = String(payload.driveFolderId || '').trim();
      if (existingFolderId) {
        try {
          orderFolder = DriveApp.getFolderById(existingFolderId);
          orderFolder.moveTo(groupFolder);
          orderFolder.setName(orderId + ' - ' + safeName);
        } catch (e) { orderFolder = null; }
      }
      if (!orderFolder) orderFolder = groupFolder.createFolder(orderId + ' - ' + safeName);

      if (Array.isArray(payload.filesList) && payload.filesList.length > 0) {
        uploadFilesToOrderFolderGAS(session, orderFolder, orderId, detailSS, payload.filesList);
      }

      if (payload.editingPendingId) {
        const cleanPid = String(payload.editingPendingId).trim();
        pidToOid[cleanPid] = orderId;
        pendingIdsToDelete[cleanPid] = true;
      }

      const tipe = String(payload.kategoriTipe || 'Bank').trim();
      const bankNama = tipe === 'Bank' ? String(payload.bankNama || '').trim() : '';
      const bankCabang = tipe === 'Bank' ? String(payload.bankCabang || '').trim() : '';
      const bankKacab = tipe === 'Bank' ? String(payload.bankKacab || '').trim() : '';
      const kategoriNama = String(payload.kategoriNama || (tipe === 'Bank' ? [bankNama, bankCabang].filter(Boolean).join(' - ') : (payload.alamat || ''))).trim();
      const scopes = Array.isArray(payload.selectedScopes) ? payload.selectedScopes : [];
      const jenisAkta = String(payload.jenisAkta || scopes.map(s => s.name).filter(Boolean).join(' + ')).trim();
      const noShgb = String(payload.noShgb || scopes.map(s => s.objekNote).filter(Boolean).join(' | ')).trim();

      orderBatch.push([
        orderId, konsumen, tipe, bankNama, bankCabang, bankKacab,
        kategoriNama, jenisAkta, String(payload.tglAkad || ''), String(payload.noAkad || ''),
        noShgb, String(payload.tglSelesai || ''), String(payload.tglAkta || ''), String(payload.noAkta || ''),
        false, '', orderFolder.getId(), nowDate, nowTs,
        groupId, groupName, groupNote
      ]);

      const allocatedRegs = [];
      scopes.forEach(function(sc, idx) {
        const sid = 'SC-' + Date.now() + '-' + oi + '-' + idx;
        const rTypeRaw = String(sc.regType || '').trim().toUpperCase();
        const autoPpat = /\b(ajb|skmht|apht|aphb|hibah|waris|tukar)\b/i.test(String(sc.name || ''));
        const rType = (rTypeRaw === 'PPAT' || rTypeRaw === 'NOTARIS' || rTypeRaw === 'PERIZINAN') ? rTypeRaw : (autoPpat ? 'PPAT' : 'NOTARIS');
        const aType = String(sc.aktaType || sc.name || 'UMUM').trim().toUpperCase();
        const objNote = String(sc.objekNote || '').trim();
        const period = (typeof resolveRegisterPeriod_ === 'function')
          ? resolveRegisterPeriod_(rType, '', tz)
          : (rType === 'PPAT' ? yearStr : (rType === 'NOTARIS' ? Utilities.formatDate(new Date(), tz, 'yyyy-MM') : 'NONE'));
        let regNum = '';
        let regPer = period;
        let repNum = '';
        if (rType !== 'PERIZINAN' && typeof getNextRegisterNumber_ === 'function') {
          const regRes = getNextRegisterNumber_(masterSS, rType, 'ALL', period);
          regNum = regRes.number;
          regPer = regRes.period;
          const repTypeKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
          const repRes = getNextRegisterNumber_(masterSS, repTypeKey, 'ALL', 'ALL');
          repNum = repRes.number;
          const fmtNo = (typeof formatRegisterNumber_ === 'function') ? formatRegisterNumber_(rType, regNum, regPer) : String(regNum);
          allocatedRegs.push(aType + ' [' + (rType === 'NOTARIS' ? 'NOTARIL' : 'PPAT') + ' ' + fmtNo + ' | Rep #' + repNum + ']');
        }
        const safeRegPer = (regPer && /^\d{4}-\d{2}$/.test(String(regPer))) ? ("'" + regPer) : regPer;
        scopeBatch.push([
          sid, orderId, String(sc.category || sc.name || 'Umum'), String(sc.name || '-'), Number(sc.cost) || 0,
          'belum', false, '', '', String(sc.picStaffId || ''), String(sc.picName || ''), 0,
          rType, aType, objNote, regNum, safeRegPer, repNum
        ]);
      });

      const akadDocs = Array.isArray(payload.akadBroughtDocs) ? payload.akadBroughtDocs : [];
      akadDocs.forEach(function(docName, dIdx) {
        const cleanDoc = String(docName || '').trim();
        if (!cleanDoc) return;
        akadBatch.push(['AD-' + Date.now() + '-' + oi + '-' + dIdx, orderId, cleanDoc, 'di_mitra', nowDate, 'Dibawa saat akad (Upload Massal).', 'belum', 'awal', '']);
      });

      logBatch.push([
        'LOG-' + Date.now() + '-' + oi, orderId, nowTs, actorLabel,
        'INPUT ORDER MASSAL EXCEL',
        groupName + ' • ' + konsumen + (allocatedRegs.length ? (' • ' + allocatedRegs.join(', ')) : '')
      ]);
      createdIds.push(orderId);
    }

    if (orderBatch.length > 0) sOrders.getRange(sOrders.getLastRow() + 1, 1, orderBatch.length, 22).setValues(orderBatch);
    if (scopeBatch.length > 0) {
      const startSc = sScopes.getLastRow() + 1;
      sScopes.getRange(startSc, 1, scopeBatch.length, 18).setValues(scopeBatch);
      sScopes.getRange(startSc, 17, scopeBatch.length, 1).setNumberFormat('@');
    }
    if (akadBatch.length > 0) sAkad.getRange(sAkad.getLastRow() + 1, 1, akadBatch.length, 9).setValues(akadBatch);
    if (logBatch.length > 0) sLogs.getRange(sLogs.getLastRow() + 1, 1, logBatch.length, 6).setValues(logBatch);

    // Migrasi file Drive dari PND- ke ORD- (batch single-pass)
    if (sFilesMig && Object.keys(pidToOid).length > 0 && sFilesMig.getLastRow() > 1) {
      const fRows = sFilesMig.getDataRange().getValues();
      let changed = false;
      for (let i = 1; i < fRows.length; i++) {
        const tid = String(fRows[i][1] || '').trim();
        if (pidToOid[tid]) { fRows[i][1] = pidToOid[tid]; changed = true; }
      }
      if (changed) {
        sFilesMig.getRange(1, 2, fRows.length, 1).setValues(fRows.map(r => [r[1]]));
      }
    }

    // Hapus draft pending yang sudah disubmit atau disilang (1 pass descending, anti-duplikat)
    if (sPending && Object.keys(pendingIdsToDelete).length > 0 && sPending.getLastRow() > 1) {
      const pRows = sPending.getDataRange().getValues();
      const delIdx = [];
      for (let i = 1; i < pRows.length; i++) {
        if (pendingIdsToDelete[String(pRows[i][0] || '').trim()]) delIdx.push(i + 1);
      }
      delIdx.sort((a, b) => b - a).forEach(r => sPending.deleteRow(r));
    }

    return {
      success: true,
      count: createdIds.length,
      orderIds: createdIds,
      groupId: groupId,
      groupName: groupName,
      groupFolderId: groupFolder.getId(),
      message: createdIds.length + ' order berhasil masuk ke Monitor dalam "' + groupName + '".'
    };
  });
}

/**
 * URUTAN 8C/8E: Simpan / Update Massal ke Draft Pending dalam Folder Grup Drive (ANTI-DUPLIKAT).
 */
function saveBulkPendingOrdersGAS(token, ordersList, groupMeta) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canEdit');
  if (!Array.isArray(ordersList) || ordersList.length === 0) {
    throw new Error('Daftar order massal kosong.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    setupSheetMenu1(masterSS, detailSS);

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const dStamp = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm');
    const pendingRoot = DriveApp.getFolderById(session.pendingFolderId || session.rootFolderId);

    const gm = groupMeta || {};
    const groupId = String(gm.groupId || ('GRP-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 8999))).trim();
    const groupName = String(gm.groupName || ('Grup Upload Massal ' + dStamp)).trim();
    const groupNote = 'Asal: ' + groupName;

    let groupFolder = null;
    if (gm.groupFolderId) {
      try { groupFolder = DriveApp.getFolderById(String(gm.groupFolderId).trim()); } catch (e) { groupFolder = null; }
    }
    if (!groupFolder) groupFolder = getOrCreateGroupFolder_(pendingRoot, groupId, groupName);

    const sPending = masterSS.getSheetByName('Pending_Orders');
    const existingRows = sPending.getDataRange().getValues();
    const rowById = {};
    for (let i = 1; i < existingRows.length; i++) {
      const pid = String(existingRows[i][0] || '').trim();
      if (pid) rowById[pid] = i + 1;
    }

    const removedSet = {};
    (Array.isArray(gm.removedPendingIds) ? gm.removedPendingIds : []).forEach(function(id) {
      if (id) removedSet[String(id).trim()] = true;
    });

    const newRowsBatch = [];
    let updatedCount = 0;

    for (let oi = 0; oi < ordersList.length; oi++) {
      const payload = JSON.parse(JSON.stringify(ordersList[oi] || {}));
      const konsumen = String(payload.konsumen || '').trim();
      if (!konsumen) continue;
      const filesList = Array.isArray(payload.filesList) ? payload.filesList : [];
      delete payload.filesList;

      const editPid = String(payload.editingPendingId || '').trim();
      const pendingId = (editPid && rowById[editPid]) ? editPid : ('PND-' + Math.floor(10000 + Math.random() * 89999) + (oi > 0 ? oi : ''));
      const safeName = konsumen.replace(/[\\/:*?"<>|]/g, '_');

      let draftFolder = null;
      if (payload.driveFolderId) {
        try { draftFolder = DriveApp.getFolderById(String(payload.driveFolderId).trim()); } catch (e) { draftFolder = null; }
      }
      if (!draftFolder) draftFolder = groupFolder.createFolder(pendingId + ' - ' + safeName);

      if (filesList.length > 0) {
        uploadFilesToOrderFolderGAS(session, draftFolder, pendingId, detailSS, filesList);
      }

      payload.groupId = groupId;
      payload.groupName = groupName;
      payload.groupNote = groupNote;
      payload.groupFolderId = groupFolder.getId();
      payload.driveFolderId = draftFolder.getId();
      delete payload.editingPendingId;

      const rowArr = [pendingId, konsumen, payload.kategoriNama || '', JSON.stringify(payload), draftFolder.getId(), nowStr];
      if (editPid && rowById[editPid]) {
        sPending.getRange(rowById[editPid], 1, 1, 6).setValues([rowArr]);
        updatedCount++;
      } else {
        newRowsBatch.push(rowArr);
      }
    }

    if (newRowsBatch.length > 0) {
      sPending.getRange(sPending.getLastRow() + 1, 1, newRowsBatch.length, 6).setValues(newRowsBatch);
    }

    // Hapus baris draft yang disilang (1 pass descending)
    const delRows = [];
    Object.keys(removedSet).forEach(function(pid) {
      if (rowById[pid]) delRows.push(rowById[pid]);
    });
    delRows.sort((a, b) => b - a).forEach(r => sPending.deleteRow(r));

    const totalSaved = updatedCount + newRowsBatch.length;
    return {
      success: true,
      count: totalSaved,
      updatedCount: updatedCount,
      removedCount: delRows.length,
      groupId: groupId,
      groupName: groupName,
      message: totalSaved + ' draft tersimpan di "' + groupName + '"' + (delRows.length ? (' (' + delRows.length + ' dihapus).') : '.')
    };
  });
}

/**
 * URUTAN 8C: Pisahkan (Split) 1 atau semua Draft Pending keluar dari Folder Grup Drive.
 */
function splitPendingFromGroupGAS(token, pendingIds) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canEdit');
  if (!Array.isArray(pendingIds) || pendingIds.length === 0) {
    throw new Error('Tidak ada draft yang dipilih.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sPending = masterSS.getSheetByName('Pending_Orders');
    const pendingRoot = DriveApp.getFolderById(session.pendingFolderId || session.rootFolderId);
    const rows = sPending.getDataRange().getValues();
    const idSet = {};
    pendingIds.forEach(function(id) { idSet[String(id || '').trim()] = true; });
    let movedCount = 0;

    for (let i = 1; i < rows.length; i++) {
      const pid = String(rows[i][0] || '').trim();
      if (!idSet[pid]) continue;
      let parsed = {};
      try { parsed = JSON.parse(String(rows[i][3] || '{}')); } catch (e) { continue; }
      const oldGroupName = String(parsed.groupName || '').trim();
      const folderId = String(rows[i][4] || parsed.driveFolderId || '').trim();
      if (folderId) {
        try { DriveApp.getFolderById(folderId).moveTo(pendingRoot); } catch (e) {}
      }
      parsed.groupId = '';
      parsed.groupName = '';
      parsed.groupFolderId = '';
      if (oldGroupName) parsed.groupNote = 'Ex-' + oldGroupName;
      sPending.getRange(i + 1, 4).setValue(JSON.stringify(parsed));
      movedCount++;
    }

    return { success: true, count: movedCount, message: movedCount + ' draft berhasil dipisahkan dari grup.' };
  });
}

/**
 * URUTAN 8C: Submit seluruh Draft Pending dari sebuah Grup ke Monitor (dengan Folder Grup Drive).
 */
function submitPendingGroupToMonitorGAS(token, pendingIds, groupMeta) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canFinalizePending');
  if (!Array.isArray(pendingIds) || pendingIds.length === 0) {
    throw new Error('Tidak ada draft yang dipilih.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    setupSheetMenu1(masterSS, detailSS);

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const nowDate = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const nowTs = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm');
    const yearStr = Utilities.formatDate(new Date(), tz, 'yyyy');
    const berkasRoot = DriveApp.getFolderById(session.berkasFolderId || session.rootFolderId);
    const yfIt = berkasRoot.getFoldersByName(yearStr);
    const yearFolder = yfIt.hasNext() ? yfIt.next() : berkasRoot.createFolder(yearStr);

    const gm = groupMeta || {};
    const groupId = String(gm.groupId || ('GRP-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 8999))).trim();
    const groupName = String(gm.groupName || ('Grup Upload Massal ' + nowTs)).trim();
    const groupNote = 'Asal: ' + groupName;
    const groupFolder = getOrCreateGroupFolder_(yearFolder, groupId, groupName);

    const sPending = masterSS.getSheetByName('Pending_Orders');
    const pRows = sPending.getDataRange().getValues();
    const idSet = {};
    pendingIds.forEach(function(id) { idSet[String(id || '').trim()] = true; });

    const sOrders = ensureOrdersGroupCols_(masterSS);
    const sScopes = ensureOrderScopesRegisterCols_(detailSS);
    const sFilesMig = detailSS.getSheetByName('Order_Files');
    let sAkad = detailSS.getSheetByName('Order_Akad_Docs') || detailSS.insertSheet('Order_Akad_Docs');
    if (sAkad.getLastRow() === 0) {
      sAkad.appendRow(['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number']);
      sAkad.setFrozenRows(1);
    }
    let sLogs = logsSS.getSheetByName('Activity_Logs') || logsSS.getSheets()[0].setName('Activity_Logs');
    if (sLogs.getLastRow() === 0) sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);

    const actorLabel = (session.nama || session.namaNotaris || session.username) + ' (@' + session.username + ')';
    const orderBatch = [];
    const scopeBatch = [];
    const akadBatch = [];
    const logBatch = [];
    const rowsToDelete = [];
    const createdIds = [];
    const pidToOid = {};

    for (let i = 1; i < pRows.length; i++) {
      const pid = String(pRows[i][0] || '').trim();
      if (!idSet[pid]) continue;
      let payload = {};
      try { payload = JSON.parse(String(pRows[i][3] || '{}')); } catch (e) { continue; }
      const konsumen = String(payload.konsumen || pRows[i][1] || 'Konsumen').trim();
      const orderId = 'ORD-' + Math.floor(10000 + Math.random() * 89999) + (createdIds.length > 0 ? createdIds.length : '');
      const safeName = konsumen.replace(/[\\/:*?"<>|]/g, '_');

      let orderFolder = null;
      const oldFolderId = String(pRows[i][4] || payload.driveFolderId || '').trim();
      if (oldFolderId) {
        try {
          orderFolder = DriveApp.getFolderById(oldFolderId);
          orderFolder.moveTo(groupFolder);
          orderFolder.setName(orderId + ' - ' + safeName);
        } catch (e) { orderFolder = null; }
      }
      if (!orderFolder) orderFolder = groupFolder.createFolder(orderId + ' - ' + safeName);

      const tipe = String(payload.kategoriTipe || 'Bank').trim();
      const scopes = Array.isArray(payload.selectedScopes) ? payload.selectedScopes : [];
      const jenisAkta = String(payload.jenisAkta || scopes.map(s => s.name).filter(Boolean).join(' + ')).trim();
      const noShgb = String(payload.noShgb || scopes.map(s => s.objekNote).filter(Boolean).join(' | ')).trim();

      orderBatch.push([
        orderId, konsumen, tipe, String(payload.bankNama || ''), String(payload.bankCabang || ''), String(payload.bankKacab || ''),
        String(payload.kategoriNama || ''), jenisAkta, String(payload.tglAkad || ''), String(payload.noAkad || ''),
        noShgb, String(payload.tglSelesai || ''), String(payload.tglAkta || ''), String(payload.noAkta || ''),
        false, '', orderFolder.getId(), nowDate, nowTs,
        groupId, groupName, groupNote
      ]);

      const allocatedRegs = [];
      scopes.forEach(function(sc, idx) {
        const sid = 'SC-' + Date.now() + '-' + createdIds.length + '-' + idx;
        const rTypeRaw = String(sc.regType || '').trim().toUpperCase();
        const autoPpat = /\b(ajb|skmht|apht|aphb|hibah|waris|tukar)\b/i.test(String(sc.name || ''));
        const rType = (rTypeRaw === 'PPAT' || rTypeRaw === 'NOTARIS' || rTypeRaw === 'PERIZINAN') ? rTypeRaw : (autoPpat ? 'PPAT' : 'NOTARIS');
        const aType = String(sc.aktaType || sc.name || 'UMUM').trim().toUpperCase();
        const objNote = String(sc.objekNote || '').trim();
        const period = (typeof resolveRegisterPeriod_ === 'function')
          ? resolveRegisterPeriod_(rType, '', tz)
          : (rType === 'PPAT' ? yearStr : (rType === 'NOTARIS' ? Utilities.formatDate(new Date(), tz, 'yyyy-MM') : 'NONE'));
        let regNum = '';
        let regPer = period;
        let repNum = '';
        if (rType !== 'PERIZINAN' && typeof getNextRegisterNumber_ === 'function') {
          const regRes = getNextRegisterNumber_(masterSS, rType, 'ALL', period);
          regNum = regRes.number;
          regPer = regRes.period;
          const repTypeKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
          const repRes = getNextRegisterNumber_(masterSS, repTypeKey, 'ALL', 'ALL');
          repNum = repRes.number;
          const fmtNo = (typeof formatRegisterNumber_ === 'function') ? formatRegisterNumber_(rType, regNum, regPer) : String(regNum);
          allocatedRegs.push(aType + ' [' + (rType === 'NOTARIS' ? 'NOTARIL' : 'PPAT') + ' ' + fmtNo + ' | Rep #' + repNum + ']');
        }
        const safeRegPer = (regPer && /^\d{4}-\d{2}$/.test(String(regPer))) ? ("'" + regPer) : regPer;
        scopeBatch.push([
          sid, orderId, String(sc.category || sc.name || 'Umum'), String(sc.name || '-'), Number(sc.cost) || 0,
          'belum', false, '', '', String(sc.picStaffId || ''), String(sc.picName || ''), 0,
          rType, aType, objNote, regNum, safeRegPer, repNum
        ]);
      });

      (payload.akadBroughtDocs || []).forEach(function(docName, dIdx) {
        const cleanDoc = String(docName || '').trim();
        if (!cleanDoc) return;
        akadBatch.push(['AD-' + Date.now() + '-' + createdIds.length + '-' + dIdx, orderId, cleanDoc, 'di_mitra', nowDate, 'Dibawa saat akad (Pending Grup).', 'belum', 'awal', '']);
      });

      logBatch.push([
        'LOG-' + Date.now() + '-' + createdIds.length, orderId, nowTs, actorLabel,
        'SUBMIT GRUP PENDING KE MONITOR',
        groupName + ' • ' + konsumen + (allocatedRegs.length ? (' • ' + allocatedRegs.join(', ')) : '')
      ]);
      pidToOid[pid] = orderId;
      createdIds.push(orderId);
      rowsToDelete.push(i + 1);
    }

    if (orderBatch.length > 0) sOrders.getRange(sOrders.getLastRow() + 1, 1, orderBatch.length, 22).setValues(orderBatch);
    if (scopeBatch.length > 0) {
      const startSc = sScopes.getLastRow() + 1;
      sScopes.getRange(startSc, 1, scopeBatch.length, 18).setValues(scopeBatch);
      sScopes.getRange(startSc, 17, scopeBatch.length, 1).setNumberFormat('@');
    }
    if (akadBatch.length > 0) sAkad.getRange(sAkad.getLastRow() + 1, 1, akadBatch.length, 9).setValues(akadBatch);
    if (logBatch.length > 0) sLogs.getRange(sLogs.getLastRow() + 1, 1, logBatch.length, 6).setValues(logBatch);

    if (sFilesMig && sFilesMig.getLastRow() > 1) {
      const fRows = sFilesMig.getDataRange().getValues();
      for (let i = 1; i < fRows.length; i++) {
        const tid = String(fRows[i][1] || '').trim();
        if (pidToOid[tid]) sFilesMig.getRange(i + 1, 2).setValue(pidToOid[tid]);
      }
    }

    rowsToDelete.sort(function(a, b) { return b - a; }).forEach(function(rIdx) {
      sPending.deleteRow(rIdx);
    });

    return {
      success: true,
      count: createdIds.length,
      message: createdIds.length + ' order dari "' + groupName + '" berhasil masuk ke Monitor.'
    };
  });
}

/**
 * URUTAN 8D: Pindahkan / Kembalikan 1 atau beberapa Draft Pending ke dalam Folder Grup (lama maupun baru).
 */
function movePendingToGroupGAS(token, pendingIds, targetGroup) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu1', 'canEdit');
  if (!Array.isArray(pendingIds) || pendingIds.length === 0) {
    throw new Error('Tidak ada draft yang dipilih.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sPending = masterSS.getSheetByName('Pending_Orders');
    const pendingRoot = DriveApp.getFolderById(session.pendingFolderId || session.rootFolderId);
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const dStamp = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');

    const tg = targetGroup || {};
    const groupId = String(tg.groupId || ('GRP-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 8999))).trim();
    const groupName = String(tg.groupName || ('Grup ' + dStamp)).trim();
    const groupFolder = getOrCreateGroupFolder_(pendingRoot, groupId, groupName);

    const rows = sPending.getDataRange().getValues();
    const idSet = {};
    pendingIds.forEach(function(id) { idSet[String(id || '').trim()] = true; });
    let movedCount = 0;

    for (let i = 1; i < rows.length; i++) {
      const pid = String(rows[i][0] || '').trim();
      if (!idSet[pid]) continue;
      let parsed = {};
      try { parsed = JSON.parse(String(rows[i][3] || '{}')); } catch (e) { continue; }
      const folderId = String(rows[i][4] || parsed.driveFolderId || '').trim();
      if (folderId) {
        try { DriveApp.getFolderById(folderId).moveTo(groupFolder); } catch (e) {}
      }
      parsed.groupId = groupId;
      parsed.groupName = groupName;
      parsed.groupFolderId = groupFolder.getId();
      parsed.groupNote = 'Asal: ' + groupName;
      sPending.getRange(i + 1, 4).setValue(JSON.stringify(parsed));
      movedCount++;
    }

    return {
      success: true,
      count: movedCount,
      groupId: groupId,
      groupName: groupName,
      message: movedCount + ' draft berhasil dimasukkan ke "' + groupName + '".'
    };
  });
}

function invalidateStorageCache_(session) {
  try {
    if (session && session.rootFolderId) {
      CacheService.getScriptCache().remove('DN_STORAGE_' + String(session.rootFolderId));
    }
  } catch (e) {}
}

/**
 * Hitung ulang kuota penyimpanan Google Drive akun Notaris secara REAL-TIME (khusus Owner).
 */
function refreshStorageQuotaRealTimeGAS(token) {
  const session = getSessionFromToken(token);
  if (!session.isOwner) throw new Error('Detail kuota penyimpanan hanya dapat dibuka oleh Owner / Notaris.');
  invalidateStorageCache_(session);
  let usedBytes = 0;
  const quotaLimitMb = Number(session.quotaLimitMb) || 1024;
  if (session.rootFolderId && typeof hitungUkuranFolderBytes === 'function') {
    usedBytes = hitungUkuranFolderBytes(DriveApp.getFolderById(session.rootFolderId));
    try {
      CacheService.getScriptCache().put('DN_STORAGE_' + String(session.rootFolderId), String(usedBytes), 300);
    } catch (e) {}
  }
  const usedMb = Number((usedBytes / (1024 * 1024)).toFixed(2));
  const usedGb = Number((usedBytes / (1024 * 1024 * 1024)).toFixed(3));
  const usagePct = quotaLimitMb > 0 ? Math.min(100, Math.round((usedMb / quotaLimitMb) * 100)) : 0;
  return {
    success: true,
    storageInfo: { usedBytes: usedBytes, usedMb: usedMb, usedGb: usedGb, quotaLimitMb: quotaLimitMb, usagePct: usagePct }
  };
}
