// =====================================================================
// FILE 1 (TAHAP 3 - UPGRADE C) : 2_Pantau_Progres.gs
// FUNGSI                       : Menu 2 (Order_Scopes, Order_Docs_Notary,
//                                Lazy-Load DB_LOGS) + Validasi RBAC
// =====================================================================

function setupSheetMenu2(detailSS, logsSS) {
  let sScopes = detailSS.getSheetByName('Order_Scopes');
  if (!sScopes) sScopes = detailSS.insertSheet('Order_Scopes');
  if (sScopes.getLastRow() === 0) {
    sScopes.getRange(1, 1, 1, 17).setValues([[
      'scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note',
      'pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period'
    ]]);
    sScopes.setFrozenRows(1);
  } else if (sScopes.getLastColumn() < 17) {
    const hdr17 = ['scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note',
      'pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period'];
    for (let c = sScopes.getLastColumn(); c < 17; c++) {
      sScopes.getRange(1, c + 1).setValue(hdr17[c]);
    }
  }

  let sDocsNotary = detailSS.getSheetByName('Order_Docs_Notary');
  if (!sDocsNotary) sDocsNotary = detailSS.insertSheet('Order_Docs_Notary');
  if (sDocsNotary.getLastRow() === 0) {
    sDocsNotary.getRange(1, 1, 1, 6).setValues([[
      'doc_id', 'order_id', 'name', 'type', 'other_text', 'asli_status'
    ]]);
    sDocsNotary.setFrozenRows(1);
  }

  if (logsSS) {
    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
    }
    if (sLogs.getLastRow() === 0) {
      sLogs.getRange(1, 1, 1, 6).setValues([[
        'log_id', 'order_id', 'timestamp', 'actor', 'action', 'note'
      ]]);
      sLogs.setFrozenRows(1);
    }
  }
}

function getOrderActivityLogsGAS(token, orderId) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canView');

  const logsSS = SpreadsheetApp.openById(session.dbLogsId);
  const sLogs = logsSS.getSheetByName('Activity_Logs');
  if (!sLogs || sLogs.getLastRow() <= 1) return [];

  const rows = sLogs.getDataRange().getValues();
  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[1]) === String(orderId)) {
      result.push({
        id: String(r[0]),
        orderId: String(r[1]),
        timestamp: String(r[2]),
        actor: String(r[3]),
        action: String(r[4]),
        note: String(r[5] || '')
      });
    }
  }
  return result.reverse();
}

function updateOrderDetailMenu2GAS(token, payload) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canEdit');
  verifySessionPassword_(session, (payload && payload.confirmPassword) || '');
  if (!payload || !payload.orderId) throw new Error('Order ID tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);
    setupSheetMenu2(detailSS, logsSS);

    const orderId = String(payload.orderId);
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');

    const sOrders = masterSS.getSheetByName('Orders');
    const orderRows = sOrders.getDataRange().getValues();
    let foundRow = -1;
    for (let i = 1; i < orderRows.length; i++) {
      if (String(orderRows[i][0]) === orderId) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) throw new Error('Order ' + orderId + ' tidak ditemukan di database.');

    sOrders.getRange(foundRow, 2, 1, 13).setValues([[
      payload.konsumen || '', payload.kategoriTipe || 'Bank', payload.bankNama || '',
      payload.bankCabang || '', payload.bankKacab || '', payload.kategoriNama || '',
      payload.jenisAkta || '', payload.tglAkad || '', payload.noAkad || '',
      payload.noShgb || '', payload.tglSelesai || '', payload.tglAkta || '', payload.noAkta || ''
    ]]);
    sOrders.getRange(foundRow, 19).setValue(nowTs);

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const curYm = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
    const sScopes = detailSS.getSheetByName('Order_Scopes');
    const maxCol = Math.max(18, sScopes.getLastColumn() || 18);
    const scopeRows = sScopes.getLastRow() > 0 ? sScopes.getRange(1, 1, sScopes.getLastRow(), maxCol).getValues() : [];
    const header18 = [
      'scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note',
      'pic_staff_id', 'pic_name', 'comment_count', 'reg_type', 'akta_type', 'objek_note', 'reg_number', 'reg_period', 'repertorium_no'
    ];
    const keptScopes = [header18];
    const oldScopeMap = {};
    for (let i = 1; i < scopeRows.length; i++) {
      const row = scopeRows[i];
      if (String(row[1]) !== orderId) {
        const norm = [];
        for (let c = 0; c < 18; c++) norm.push(row[c] !== undefined ? row[c] : '');
        if (norm[16] && /^\d{4}-\d{2}$/.test(String(norm[16]).trim())) norm[16] = "'" + String(norm[16]).trim();
        else if (norm[16] instanceof Date && typeof normalizePeriodCell_ === 'function') {
          const np = normalizePeriodCell_(norm[16], String(norm[12] || ''), tz);
          norm[16] = /^\d{4}-\d{2}$/.test(np) ? ("'" + np) : np;
        }
        keptScopes.push(norm);
      } else {
        oldScopeMap[String(row[0] || '')] = row;
      }
    }

    const changeNotes = [];
    const seenNewIds = {};
    const recycledFromEdit = [];
    const reusedNotices = [];

    (payload.scopes || []).forEach((sc, idx) => {
      const sid = String(sc.id || ('SC-' + Date.now() + '-' + idx));
      seenNewIds[sid] = true;
      const oldR = oldScopeMap[sid] || null;
      const noteVal = sc.status === 'kendala' ? (sc.issueNote || '') : (sc.status === 'proses' ? (sc.processNote || '') : '');
      const picStaffId = (sc.picStaffId !== undefined && sc.picStaffId !== null) ? String(sc.picStaffId) : (oldR ? String(oldR[9] || '') : '');
      const picName = (sc.picName !== undefined && sc.picName !== null) ? String(sc.picName) : (oldR ? String(oldR[10] || '') : '');
      const commentCount = oldR ? Math.max(Number(oldR[11] || 0), Number(sc.commentCount || 0)) : Number(sc.commentCount || 0);
      const rTypeRaw = String((sc.regType !== undefined && sc.regType !== null && sc.regType !== '') ? sc.regType : (oldR ? (oldR[12] || '') : '')).trim().toUpperCase();
      const autoPpat = /\b(ajb|skmht|apht|aphb|hibah|waris|tukar)\b/i.test(String(sc.name || ''));
      const regType = (rTypeRaw === 'PPAT' || rTypeRaw === 'NOTARIS' || rTypeRaw === 'PERIZINAN') ? rTypeRaw : (autoPpat ? 'PPAT' : 'NOTARIS');
      const aktaType = (sc.aktaType !== undefined && sc.aktaType !== null && sc.aktaType !== '') ? String(sc.aktaType) : (oldR ? String(oldR[13] || '') : String(sc.name || 'UMUM').toUpperCase());
      const objekNote = (sc.objekNote !== undefined && sc.objekNote !== null) ? String(sc.objekNote) : (oldR ? String(oldR[14] || '') : '');
      let regNumber = (sc.regNumber !== undefined && sc.regNumber !== null && sc.regNumber !== '') ? sc.regNumber : (oldR ? (oldR[15] || '') : '');
      let regPeriod = (sc.regPeriod !== undefined && sc.regPeriod !== null && sc.regPeriod !== '') ? String(sc.regPeriod) : (oldR ? String(oldR[16] || '') : '');
      let repertoriumNo = (sc.repertoriumNo !== undefined && sc.repertoriumNo !== null && sc.repertoriumNo !== '') ? sc.repertoriumNo : (oldR ? (oldR[17] || '') : '');

      // Normalisasi regPeriod yang sudah ada
      if (regPeriod && typeof normalizePeriodCell_ === 'function') {
        regPeriod = normalizePeriodCell_(regPeriod, regType, tz);
      }

      // Jika baris akta BARU ditambahkan di Menu 2 dan belum punya nomor register -> otomatis alokasi (isi nomor kosong dulu!)
      if (!oldR && (!regNumber || Number(regNumber) <= 0) && regType !== 'PERIZINAN' && typeof getNextRegisterNumber_ === 'function') {
        const allocPer = (typeof resolveRegisterPeriod_ === 'function')
          ? resolveRegisterPeriod_(regType, '', tz)
          : (regType === 'PPAT' ? curYm.slice(0, 4) : curYm);
        const regRes = getNextRegisterNumber_(masterSS, regType, 'ALL', allocPer);
        regNumber = regRes.number;
        regPeriod = regRes.period;
        const repKey = regType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
        const repRes = getNextRegisterNumber_(masterSS, repKey, 'ALL', 'ALL');
        repertoriumNo = repRes.number;
        const fmtNo = (typeof formatRegisterNumber_ === 'function') ? formatRegisterNumber_(regType, regNumber, regPeriod) : String(regNumber);
        if (regRes.recycled || repRes.recycled) {
          reusedNotices.push((regType === 'PPAT' ? 'PPAT ' : 'NOTARIL ') + fmtNo + ' (Rep #' + repertoriumNo + ')');
        }
        changeNotes.push('Tambah: ' + (sc.name || '-') + ' [' + (regType === 'PPAT' ? 'PPAT ' : 'NOTARIL ') + fmtNo + ' | Rep #' + repertoriumNo + ']' + (picName ? ' (PIC: ' + picName + ')' : ''));
      } else if (!oldR) {
        changeNotes.push('Tambah: ' + (sc.name || '-') + ' [' + (sc.category || 'Umum') + ']' + (picName ? ' (PIC: ' + picName + ')' : ''));
      } else {
        const oldPic = String(oldR[10] || '').trim();
        const newPic = picName.trim();
        if (oldPic !== newPic) changeNotes.push('PIC "' + (sc.name || '-') + '": ' + (oldPic || '-') + ' -> ' + (newPic || '-'));
        const oldCost = Number(oldR[4] || 0);
        const newCost = Number(sc.cost || 0);
        if (oldCost !== newCost) changeNotes.push('Biaya "' + (sc.name || '-') + '": Rp' + oldCost.toLocaleString('id-ID') + ' -> Rp' + newCost.toLocaleString('id-ID'));
        const oldSt = String(oldR[5] || 'belum');
        const newSt = String(sc.status || 'belum');
        if (oldSt !== newSt) changeNotes.push('Status "' + (sc.name || '-') + '": ' + oldSt + ' -> ' + newSt);
        const oldObj = String(oldR[14] || '').trim();
        if (oldObj !== objekNote.trim()) changeNotes.push('Ket. Objek "' + (sc.name || '-') + '": ' + (oldObj || '-') + ' -> ' + (objekNote.trim() || '-'));
      }

      const safeRegPer = (regPeriod && /^\d{4}-\d{2}$/.test(String(regPeriod))) ? ("'" + regPeriod) : regPeriod;
      keptScopes.push([
        sid, orderId, sc.category || 'Umum',
        sc.name || '', Number(sc.cost) || 0, sc.status || 'belum',
        Boolean(sc.isPaid), sc.paidAt || '', noteVal,
        picStaffId, picName, commentCount, regType, aktaType, objekNote, regNumber, safeRegPer, repertoriumNo
      ]);
    });

    // Lepaskan nomor register & repertorium dari baris akta tunggal yang dihapus di Menu 2
    Object.keys(oldScopeMap).forEach(oldId => {
      if (!seenNewIds[oldId]) {
        const dr = oldScopeMap[oldId];
        const rTypeDel = String(dr[12] || 'NOTARIS').trim().toUpperCase();
        const rNumDel = Number(dr[15] || 0);
        const rRepDel = Number(dr[17] || 0);
        const rPerDel = (typeof normalizePeriodCell_ === 'function') ? normalizePeriodCell_(dr[16], rTypeDel, tz) : String(dr[16] || 'ALL');
        if (rTypeDel !== 'PERIZINAN' && rNumDel > 0) {
          recycledFromEdit.push({ regType: rTypeDel, aktaType: 'ALL', regNumber: rNumDel, regPeriod: rPerDel });
        }
        if (rTypeDel !== 'PERIZINAN' && rRepDel > 0) {
          const repKeyDel = rTypeDel === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
          recycledFromEdit.push({ regType: repKeyDel, aktaType: 'ALL', regNumber: rRepDel, regPeriod: 'ALL' });
        }
        changeNotes.push('Hapus: ' + String(dr[3] || '-') + ' [' + String(dr[2] || 'Umum') + ']');
      }
    });

    if (recycledFromEdit.length && typeof recycleOrderRegisterNumbers_ === 'function') {
      recycleOrderRegisterNumbers_(masterSS, recycledFromEdit, orderId);
    }

    sScopes.clearContents();
    if (keptScopes.length > 0) {
      sScopes.getRange(1, 1, keptScopes.length, 18).setValues(keptScopes);
      if (keptScopes.length > 1) sScopes.getRange(2, 17, keptScopes.length - 1, 1).setNumberFormat('@');
    }

    // Sinkronisasi Menu 2 <-> Menu 3: simpan langsung ke 1 sumber utama Order_Akad_Docs
    if (Array.isArray(payload.akadBroughtDocs)) {
      let sAkad = detailSS.getSheetByName('Order_Akad_Docs');
      if (!sAkad) {
        sAkad = detailSS.insertSheet('Order_Akad_Docs');
        sAkad.getRange(1, 1, 1, 9).setValues([['akad_doc_id', 'order_id', 'name', 'status', 'updated_at', 'note', 'fisik_status', 'doc_type', 'ref_number']]);
        sAkad.setFrozenRows(1);
      } else if (sAkad.getLastColumn() < 9) {
        sAkad.getRange(1, 7, 1, 3).setValues([['fisik_status', 'doc_type', 'ref_number']]);
      }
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
      const nowDateOnly = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      payload.akadBroughtDocs.forEach((d, idx) => {
        keptAkad.push([
          d.id || ('AD-' + Date.now() + '-' + idx),
          orderId,
          d.name || '',
          d.status || 'di_mitra',
          d.updatedAt || nowDateOnly,
          d.note || '',
          d.fisikStatus || 'belum',
          d.docType || 'awal',
          d.refNumber || ''
        ]);
      });
      sAkad.clearContents();
      if (keptAkad.length > 0) sAkad.getRange(1, 1, keptAkad.length, 9).setValues(keptAkad);
    }

    const sLogs = logsSS.getSheetByName('Activity_Logs');
    const actorLabel = (session.nama || session.namaNotaris || session.username) + ' (@' + session.username + ')';
    const finalLogNote = changeNotes.length
      ? changeNotes.join(' | ')
      : (payload.logNote || ('Pembaruan data oleh @' + session.username));
    const finalLogAction = changeNotes.length ? 'Update Pekerjaan, Biaya & PIC' : (payload.logAction || 'Update Progres & Detail Order');
    sLogs.appendRow([
      'LOG-' + Date.now(), orderId, nowTs,
      actorLabel,
      finalLogAction,
      finalLogNote
    ]);

    return { success: true, message: 'Perubahan Order ' + orderId + ' berhasil disimpan ke Sheets.' };
  });
}

function deleteOrderMenu2GAS(token, orderId, deleteReason, confirmPassword) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canDeletePermanent');
  verifySessionPassword_(session, confirmPassword || '');
  const reason = String(deleteReason || '').trim();
  if (!reason) throw new Error('Alasan penghapusan wajib diisi.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const logsSS = SpreadsheetApp.openById(session.dbLogsId);

    const sOrders = masterSS.getSheetByName('Orders');
    const oRows = sOrders.getDataRange().getValues();
    let targetKonsumen = '-';
    let targetMitra = '-';
    let targetAkta = '-';
    let targetFolderId = '';

    for (let i = oRows.length - 1; i >= 1; i--) {
      if (String(oRows[i][0] || '').trim() === String(orderId).trim()) {
        targetKonsumen = String(oRows[i][1] || '-');
        targetMitra = String(oRows[i][2] || 'Mitra') + ' - ' + String(oRows[i][6] || '-');
        targetAkta = String(oRows[i][7] || '-');
        targetFolderId = String(oRows[i][16] || '').trim();
        sOrders.deleteRow(i + 1);
      }
    }

    // Kumpulkan nomor register (PPAT/NOTARIL) DAN Repertorium dari Order_Scopes sebelum dihapus untuk di-recycle
    const regToRecycle = [];
    const tzDel = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const sScopesPre = detailSS.getSheetByName('Order_Scopes');
    if (sScopesPre && sScopesPre.getLastRow() > 1 && sScopesPre.getLastColumn() >= 17) {
      const srPre = sScopesPre.getDataRange().getValues();
      for (let k = 1; k < srPre.length; k++) {
        if (String(srPre[k][1] || '').trim() === String(orderId).trim()) {
          const rType = String(srPre[k][12] || 'NOTARIS').trim().toUpperCase();
          if (rType === 'PERIZINAN') continue;
          const rPer = (typeof normalizePeriodCell_ === 'function') ? normalizePeriodCell_(srPre[k][16], rType, tzDel) : String(srPre[k][16] || 'ALL');
          const rNum = Number(srPre[k][15] || 0);
          const rRep = Number(srPre[k][17] || 0);
          if (rNum > 0) {
            regToRecycle.push({ regType: rType, aktaType: 'ALL', regNumber: rNum, regPeriod: rPer });
          }
          if (rRep > 0) {
            const repKey = rType === 'PPAT' ? 'REPERTORIUM_PPAT' : 'REPERTORIUM_NOTARIS';
            regToRecycle.push({ regType: repKey, aktaType: 'ALL', regNumber: rRep, regPeriod: 'ALL' });
          }
        }
      }
    }
    if (regToRecycle.length && typeof recycleOrderRegisterNumbers_ === 'function') {
      recycleOrderRegisterNumbers_(masterSS, regToRecycle, orderId);
    }

    ['Order_Scopes', 'Order_Docs_Notary', 'Order_Akad_Docs', 'Notary_Steps', 'Order_Files', 'Scope_Comments'].forEach(sheetName => {
      const sh = detailSS.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() <= 1) return;
      const rows = sh.getDataRange().getValues();
      const kept = [rows[0]];
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][1] || '').trim() !== String(orderId).trim()) kept.push(rows[i]);
      }
      sh.clearContents();
      sh.getRange(1, 1, kept.length, rows[0].length).setValues(kept);
    });

    if (targetFolderId) {
      try {
        const folder = DriveApp.getFolderById(targetFolderId);
        folder.setTrashed(true);
        if (typeof invalidateStorageCache_ === 'function') invalidateStorageCache_(session);
      } catch (e) {}
    }

    let sLogs = logsSS.getSheetByName('Activity_Logs');
    if (!sLogs) {
      sLogs = logsSS.getSheets()[0];
      sLogs.setName('Activity_Logs');
      sLogs.appendRow(['log_id', 'order_id', 'timestamp', 'actor', 'action', 'note']);
    }
    const nowTs = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
    sLogs.appendRow([
      'LOG-' + Date.now(), String(orderId), nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      'HAPUS PERMANEN ORDER',
      'Debitur: ' + targetKonsumen + ' (' + targetMitra + ' • ' + targetAkta + ') | Alasan: ' + reason
    ]);

    return { success: true, message: 'Order ' + orderId + ' (' + targetKonsumen + ') berhasil dihapus permanen & dicatat di Log Owner.' };
  });
}


/**
 * URUTAN 8C: Pisahkan (Split) 1 atau semua Order di Monitor keluar dari Folder Grup Drive.
 */
function splitOrdersFromGroupMenu2GAS(token, orderIds) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canEdit');
  if (!Array.isArray(orderIds) || orderIds.length === 0) {
    throw new Error('Tidak ada order yang dipilih.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sOrders = masterSS.getSheetByName('Orders');
    if (sOrders.getLastColumn() < 22) {
      const gHdrs = ['group_id', 'group_name', 'group_note'];
      for (let c = Math.max(19, sOrders.getLastColumn()); c < 22; c++) {
        sOrders.getRange(1, c + 1).setValue(gHdrs[c - 19]);
      }
    }

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const yearStr = Utilities.formatDate(new Date(), tz, 'yyyy');
    const berkasRoot = DriveApp.getFolderById(session.berkasFolderId || session.rootFolderId);
    const yfIt = berkasRoot.getFoldersByName(yearStr);
    const yearFolder = yfIt.hasNext() ? yfIt.next() : berkasRoot.createFolder(yearStr);

    const rows = sOrders.getDataRange().getValues();
    const idSet = {};
    orderIds.forEach(function(id) { idSet[String(id || '').trim()] = true; });
    let movedCount = 0;

    for (let i = 1; i < rows.length; i++) {
      const oid = String(rows[i][0] || '').trim();
      if (!idSet[oid]) continue;
      const oldGroupName = String(rows[i][20] || '').trim();
      const folderId = String(rows[i][16] || '').trim();
      if (folderId) {
        try { DriveApp.getFolderById(folderId).moveTo(yearFolder); } catch (e) {}
      }
      sOrders.getRange(i + 1, 20, 1, 3).setValues([['', '', oldGroupName ? ('Ex-' + oldGroupName) : String(rows[i][21] || '')]]);
      if (typeof appendActivityLog_ === 'function') {
        appendActivityLog_(session, oid, 'PISAH DARI GRUP', 'Dipisahkan dari ' + (oldGroupName || 'grup upload massal') + ' menjadi order mandiri (folder Drive dipindah keluar).');
      }
      movedCount++;
    }

    return { success: true, count: movedCount, message: movedCount + ' order berhasil dipisahkan dari grup.' };
  });
}

/**
 * URUTAN 8D: Pindahkan / Kembalikan 1 atau beberapa Order di Monitor ke dalam Folder Grup (lama maupun baru).
 */
function moveOrdersToGroupMenu2GAS(token, orderIds, targetGroup) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canEdit');
  if (!Array.isArray(orderIds) || orderIds.length === 0) {
    throw new Error('Tidak ada order yang dipilih.');
  }

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const sOrders = masterSS.getSheetByName('Orders');
    if (sOrders.getLastColumn() < 22) {
      const gHdrs = ['group_id', 'group_name', 'group_note'];
      for (let c = Math.max(19, sOrders.getLastColumn()); c < 22; c++) {
        sOrders.getRange(1, c + 1).setValue(gHdrs[c - 19]);
      }
    }

    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const yearStr = Utilities.formatDate(new Date(), tz, 'yyyy');
    const dStamp = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    const berkasRoot = DriveApp.getFolderById(session.berkasFolderId || session.rootFolderId);
    const yfIt = berkasRoot.getFoldersByName(yearStr);
    const yearFolder = yfIt.hasNext() ? yfIt.next() : berkasRoot.createFolder(yearStr);

    const tg = targetGroup || {};
    const groupId = String(tg.groupId || ('GRP-' + Utilities.formatDate(new Date(), tz, 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 8999))).trim();
    const groupName = String(tg.groupName || ('Grup ' + dStamp)).trim();
    const safeGName = groupName.replace(/[\\/:*?"<>|]/g, '_');
    const fullGName = '[' + groupId + '] ' + safeGName;
    const gfIt = yearFolder.getFoldersByName(fullGName);
    const groupFolder = gfIt.hasNext() ? gfIt.next() : yearFolder.createFolder(fullGName);

    const rows = sOrders.getDataRange().getValues();
    const idSet = {};
    orderIds.forEach(function(id) { idSet[String(id || '').trim()] = true; });
    let movedCount = 0;

    for (let i = 1; i < rows.length; i++) {
      const oid = String(rows[i][0] || '').trim();
      if (!idSet[oid]) continue;
      const folderId = String(rows[i][16] || '').trim();
      if (folderId) {
        try { DriveApp.getFolderById(folderId).moveTo(groupFolder); } catch (e) {}
      }
      sOrders.getRange(i + 1, 20, 1, 3).setValues([[groupId, groupName, 'Asal: ' + groupName]]);
      if (typeof appendActivityLog_ === 'function') {
        appendActivityLog_(session, oid, 'GABUNG KE GRUP', 'Dimasukkan ke "' + groupName + '" (folder Drive dipindah ke dalam folder grup).');
      }
      movedCount++;
    }

    return {
      success: true,
      count: movedCount,
      groupId: groupId,
      groupName: groupName,
      message: movedCount + ' order berhasil dimasukkan ke "' + groupName + '".'
    };
  });
}
