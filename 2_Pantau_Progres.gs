// =====================================================================
// FILE 1 (TAHAP 3 - UPGRADE C) : 2_Pantau_Progres.gs
// FUNGSI                       : Menu 2 (Order_Scopes, Order_Docs_Notary,
//                                Lazy-Load DB_LOGS) + Validasi RBAC
// =====================================================================

function setupSheetMenu2(detailSS, logsSS) {
  let sScopes = detailSS.getSheetByName('Order_Scopes');
  if (!sScopes) sScopes = detailSS.insertSheet('Order_Scopes');
  if (sScopes.getLastRow() === 0) {
    sScopes.getRange(1, 1, 1, 9).setValues([[
      'scope_id', 'order_id', 'category', 'name', 'cost', 'status', 'is_paid', 'paid_at', 'note'
    ]]);
    sScopes.setFrozenRows(1);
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

    const sScopes = detailSS.getSheetByName('Order_Scopes');
    const scopeRows = sScopes.getDataRange().getValues();
    const keptScopes = [scopeRows[0]];
    for (let i = 1; i < scopeRows.length; i++) {
      if (String(scopeRows[i][1]) !== orderId) keptScopes.push(scopeRows[i]);
    }
    (payload.scopes || []).forEach((sc, idx) => {
      const noteVal = sc.status === 'kendala' ? (sc.issueNote || '') : (sc.status === 'proses' ? (sc.processNote || '') : '');
      keptScopes.push([
        sc.id || ('SC-' + Date.now() + '-' + idx), orderId, sc.category || 'Umum',
        sc.name || '', Number(sc.cost) || 0, sc.status || 'belum',
        Boolean(sc.isPaid), sc.paidAt || '', noteVal
      ]);
    });
    sScopes.clearContents();
    if (keptScopes.length > 0) sScopes.getRange(1, 1, keptScopes.length, 9).setValues(keptScopes);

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
    sLogs.appendRow([
      'LOG-' + Date.now(), orderId, nowTs,
      session.namaNotaris + ' (@' + session.username + ')',
      payload.logAction || 'Update Progres & Detail Order',
      payload.logNote || ('Pembaruan data oleh @' + session.username)
    ]);

    return { success: true, message: 'Perubahan Order ' + orderId + ' berhasil disimpan ke Sheets.' };
  });
}

function deleteOrderMenu2GAS(token, orderId, deleteReason) {
  const session = getSessionFromToken(token);
  assertStaffPermissionGAS(session, 'menu2', 'canDeletePermanent');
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

    // Kumpulkan nomor register dari Order_Scopes sebelum dihapus untuk di-recycle
    const regToRecycle = [];
    const sScopesPre = detailSS.getSheetByName('Order_Scopes');
    if (sScopesPre && sScopesPre.getLastRow() > 1 && sScopesPre.getLastColumn() >= 17) {
      const srPre = sScopesPre.getDataRange().getValues();
      for (let k = 1; k < srPre.length; k++) {
        if (String(srPre[k][1] || '').trim() === String(orderId).trim()) {
          const rNum = Number(srPre[k][15] || 0);
          if (rNum > 0) {
            regToRecycle.push({
              regType: String(srPre[k][12] || 'NOTARIS'),
              aktaType: String(srPre[k][13] || 'UMUM'),
              regNumber: rNum,
              regPeriod: String(srPre[k][16] || 'ALL')
            });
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
