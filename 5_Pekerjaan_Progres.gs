// =====================================================================
// FILE: 5_Pekerjaan_Progres.gs (URUTAN 6 / UPDATE 10)
// FUNGSI: Menu 5 - Pekerjaan & Progres PIC, Default PIC per Pekerjaan,
//         Langkah Kerja Internal (Notary_Steps + scope_id), &
//         Komentar/Kendala (Scope_Comments) terintegrasi ke Menu 2.
// =====================================================================

function ensureMenu5Sheets_(masterSS, detailSS) {
  if (masterSS) {
    let sPic = masterSS.getSheetByName('Pic_Defaults');
    if (!sPic) {
      sPic = masterSS.insertSheet('Pic_Defaults');
      sPic.getRange(1, 1, 1, 6).setValues([[
        'default_id', 'category', 'scope_name', 'pic_staff_id', 'pic_name', 'updated_at'
      ]]);
      sPic.setFrozenRows(1);
    }
  }

  if (detailSS) {
    let sScopes = detailSS.getSheetByName('Order_Scopes');
    if (sScopes) {
      if (sScopes.getLastRow() === 0) {
        sScopes.getRange(1, 1, 1, 9).setValues([[
          'scope_id', 'order_id', 'name', 'fee', 'status', 'note', 'pic_staff_id', 'pic_name', 'comment_count'
        ]]);
        sScopes.setFrozenRows(1);
      } else if (sScopes.getLastColumn() < 9) {
        const curCols = sScopes.getLastColumn();
        const extra = ['pic_staff_id', 'pic_name', 'comment_count'];
        for (let c = curCols; c < 9; c++) {
          const h = extra[c - 6] || ('col_' + (c + 1));
          sScopes.getRange(1, c + 1).setValue(h);
        }
      }
    }

    let sSteps = detailSS.getSheetByName('Notary_Steps');
    if (sSteps) {
      if (sSteps.getLastRow() === 0) {
        sSteps.getRange(1, 1, 1, 6).setValues([[
          'step_id', 'order_id', 'step_order', 'label', 'done', 'scope_id'
        ]]);
        sSteps.setFrozenRows(1);
      } else if (sSteps.getLastColumn() < 6) {
        sSteps.getRange(1, 6).setValue('scope_id');
      }
    }

    let sComments = detailSS.getSheetByName('Scope_Comments');
    if (!sComments) {
      sComments = detailSS.insertSheet('Scope_Comments');
      sComments.getRange(1, 1, 1, 6).setValues([[
        'comment_id', 'order_id', 'scope_id', 'actor', 'message', 'created_at'
      ]]);
      sComments.setFrozenRows(1);
    }
  }
}

/**
 * Mengambil seluruh data untuk Menu 5 (Pekerjaan & Progres PIC)
 */
function getMenu5WorkspaceGAS(token) {
  const session = getSessionFromToken(token);
  const perms = session.permissions || {};
  const canMenu5 = session.isOwner || Boolean(perms.menus && perms.menus.menu5) || Boolean(perms.isPicProgress);
  if (!canMenu5) {
    throw new Error('Akses ditolak. Akun Anda tidak memiliki izin membuka Menu Pekerjaan & Progres.');
  }

  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const detailSS = SpreadsheetApp.openById(session.dbDetailId);
  ensureMenu5Sheets_(masterSS, detailSS);

  // Staff list (PIC candidates)
  const staffList = [];
  const sStaff = masterSS.getSheetByName('Staff_Users');
  if (sStaff && sStaff.getLastRow() > 1) {
    const sRows = sStaff.getRange(1, 1, sStaff.getLastRow(), Math.max(10, sStaff.getLastColumn())).getValues();
    for (let i = 1; i < sRows.length; i++) {
      const sr = sRows[i];
      if (String(sr[5] || 'AKTIF').toUpperCase() !== 'AKTIF') continue;
      let sp = {};
      try { if (sr[9]) sp = JSON.parse(String(sr[9])); } catch (e) {}
      staffList.push({
        staffId: String(sr[0] || ''),
        nama: String(sr[1] || ''),
        username: String(sr[2] || ''),
        isPicProgress: Boolean(sp.isPicProgress || (sp.menus && sp.menus.menu5))
      });
    }
  }

  // Pic Defaults
  const picDefaults = [];
  const sPic = masterSS.getSheetByName('Pic_Defaults');
  if (sPic && sPic.getLastRow() > 1) {
    const pRows = sPic.getDataRange().getValues();
    for (let i = 1; i < pRows.length; i++) {
      const r = pRows[i];
      picDefaults.push({
        defaultId: String(r[0] || ''),
        category: String(r[1] || ''),
        scopeName: String(r[2] || ''),
        picStaffId: String(r[3] || ''),
        picName: String(r[4] || ''),
        updatedAt: String(r[5] || '')
      });
    }
  }

  // Orders map
  const sOrders = masterSS.getSheetByName('Orders');
  const orderMap = {};
  const orders = [];
  if (sOrders && sOrders.getLastRow() > 1) {
    const oRows = sOrders.getDataRange().getValues();
    for (let i = 1; i < oRows.length; i++) {
      const r = oRows[i];
      const oid = String(r[0] || '').trim();
      if (!oid) continue;
      const item = {
        id: oid,
        konsumen: String(r[1] || '-'),
        kategoriNama: String(r[3] || r[2] || '-'),
        noShgb: String(r[5] || '-'),
        status: String(r[8] || 'Proses'),
        scopes: [],
        steps: []
      };
      orderMap[oid] = item;
      orders.push(item);
    }
  }

  // Comments grouped by scope_id
  const commentsByScope = {};
  const sComments = detailSS.getSheetByName('Scope_Comments');
  if (sComments && sComments.getLastRow() > 1) {
    const cRows = sComments.getDataRange().getValues();
    for (let i = 1; i < cRows.length; i++) {
      const r = cRows[i];
      const sid = String(r[2] || '').trim();
      if (!sid) continue;
      if (!commentsByScope[sid]) commentsByScope[sid] = [];
      commentsByScope[sid].push({
        commentId: String(r[0] || ''),
        orderId: String(r[1] || ''),
        scopeId: sid,
        actor: String(r[3] || ''),
        message: String(r[4] || ''),
        createdAt: String(r[5] || '')
      });
    }
  }

  // Steps grouped by order_id & optional scope_id
  const sSteps = detailSS.getSheetByName('Notary_Steps');
  if (sSteps && sSteps.getLastRow() > 1) {
    const stRows = sSteps.getDataRange().getValues();
    for (let i = 1; i < stRows.length; i++) {
      const r = stRows[i];
      const oid = String(r[1] || '').trim();
      if (!orderMap[oid]) continue;
      orderMap[oid].steps.push({
        stepId: String(r[0] || ''),
        orderId: oid,
        stepOrder: Number(r[2] || i),
        label: String(r[3] || ''),
        done: String(r[4]).toLowerCase() === 'true' || r[4] === true,
        scopeId: String(r[5] || '').trim()
      });
    }
  }

  // Scopes
  const sScopes = detailSS.getSheetByName('Order_Scopes');
  if (sScopes && sScopes.getLastRow() > 1) {
    const scRows = sScopes.getDataRange().getValues();
    for (let i = 1; i < scRows.length; i++) {
      const r = scRows[i];
      const oid = String(r[1] || '').trim();
      if (!orderMap[oid]) continue;
      const scopeId = String(r[0] || '').trim();
      const comList = commentsByScope[scopeId] || [];
      orderMap[oid].scopes.push({
        scopeId: scopeId,
        orderId: oid,
        category: String(r[2] || ''),
        name: String(r[3] || ''),
        cost: Number(r[4] || 0),
        status: String(r[5] || 'Proses'),
        note: String(r[8] || ''),
        picStaffId: String(r[9] || '').trim(),
        picName: String(r[10] || '').trim(),
        commentCount: Math.max(Number(r[11] || 0), comList.length),
        regType: String(r[12] || ''),
        aktaType: String(r[13] || ''),
        objekNote: String(r[14] || ''),
        regNumber: r[15] || '',
        regPeriod: String(r[16] || ''),
        comments: comList
      });
    }
  }

  // Filter ketat di backend: staf non-Owner HANYA melihat tugas miliknya sendiri atau yang belum ada PIC
  const meIdCheck = String(session.staffId || session.notarisId || '').trim();
  const meNameCheck = String(session.nama || session.namaNotaris || session.username || '').trim().toLowerCase();
  const visibleOrders = session.isOwner
    ? orders
    : orders.map(function(o) {
        o.scopes = (o.scopes || []).filter(function(sc) {
          const isMine = (meIdCheck && sc.picStaffId === meIdCheck) || (meNameCheck && sc.picName && sc.picName.toLowerCase() === meNameCheck);
          const isUnassigned = !sc.picStaffId && !sc.picName;
          return isMine || isUnassigned;
        });
        return o;
      }).filter(function(o) { return o.scopes.length > 0; });

  const visibleStaffList = session.isOwner
    ? staffList
    : staffList.filter(function(st) { return String(st.staffId) === meIdCheck; });

  return {
    success: true,
    isOwner: Boolean(session.isOwner),
    currentUser: {
      staffId: meIdCheck,
      nama: String(session.nama || session.namaNotaris || session.username || ''),
      username: String(session.username || '')
    },
    orders: visibleOrders,
    staffList: visibleStaffList,
    picDefaults: picDefaults
  };
}

/**
 * Ubah PIC pekerjaan (scope) di Menu 5 + catat di Activity_Logs
 */
function updateScopePicMenu5GAS(token, orderId, scopeId, picStaffId, picName) {
  const session = getSessionFromToken(token);
  const canEditPic = session.isOwner || Boolean(session.permissions && session.permissions.actions && session.permissions.actions.canEdit);
  if (!canEditPic) throw new Error('Anda tidak memiliki izin mengubah PIC pekerjaan.');

  const cleanOid = String(orderId || '').trim();
  const cleanSid = String(scopeId || '').trim();
  if (!cleanOid || !cleanSid) throw new Error('Data order/pekerjaan tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    ensureMenu5Sheets_(masterSS, detailSS);

    const sScopes = detailSS.getSheetByName('Order_Scopes');
    if (!sScopes || sScopes.getLastRow() <= 1) throw new Error('Sheet Order_Scopes kosong.');
    const rows = sScopes.getDataRange().getValues();
    let updatedName = '';
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === cleanSid && String(rows[i][1] || '').trim() === cleanOid) {
        sScopes.getRange(i + 1, 10, 1, 2).setValues([[String(picStaffId || '').trim(), String(picName || '').trim()]]);
        updatedName = String(rows[i][3] || cleanSid);
        break;
      }
    }
    if (!updatedName) throw new Error('Pekerjaan tidak ditemukan.');

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOid, 'PERUBAHAN PIC', 'PIC pekerjaan "' + updatedName + '" diubah menjadi: ' + (picName || 'Belum ditentukan'));
    }
    return { success: true, message: 'PIC pekerjaan "' + updatedName + '" berhasil diperbarui.' };
  });
}

/**
 * Tambah langkah kerja baru (terhubung ke scope_id di Notary_Steps)
 */
function addScopeStepMenu5GAS(token, orderId, scopeId, label) {
  const session = getSessionFromToken(token);
  const perms = session.permissions || {};
  const canUpdate = session.isOwner || Boolean(perms.isPicProgress) || Boolean(perms.actions && perms.actions.canEdit);
  if (!canUpdate) throw new Error('Anda tidak memiliki izin menambah langkah kerja.');

  const cleanOid = String(orderId || '').trim();
  const cleanSid = String(scopeId || '').trim();
  const cleanLabel = String(label || '').trim();
  if (!cleanOid || !cleanLabel) throw new Error('Order dan uraian langkah wajib diisi.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    ensureMenu5Sheets_(masterSS, detailSS);

    const sSteps = detailSS.getSheetByName('Notary_Steps');
    const stepId = 'STP-' + Date.now() + '-' + Math.floor(Math.random() * 100);
    const nextOrder = sSteps.getLastRow();
    sSteps.appendRow([stepId, cleanOid, nextOrder, cleanLabel, false, cleanSid]);

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOid, 'TAMBAH LANGKAH PROGRES', 'Menambah langkah: ' + cleanLabel);
    }
    return {
      success: true,
      step: { stepId: stepId, orderId: cleanOid, stepOrder: nextOrder, label: cleanLabel, done: false, scopeId: cleanSid }
    };
  });
}

/**
 * Centang / batal centang langkah kerja di Notary_Steps
 */
function toggleScopeStepMenu5GAS(token, orderId, stepId, done) {
  const session = getSessionFromToken(token);
  const perms = session.permissions || {};
  const canUpdate = session.isOwner || Boolean(perms.isPicProgress) || Boolean(perms.actions && perms.actions.canEdit);
  if (!canUpdate) throw new Error('Anda tidak memiliki izin memperbarui status langkah.');

  const cleanOid = String(orderId || '').trim();
  const cleanStp = String(stepId || '').trim();
  if (!cleanOid || !cleanStp) throw new Error('Data langkah tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    ensureMenu5Sheets_(masterSS, detailSS);

    const sSteps = detailSS.getSheetByName('Notary_Steps');
    const rows = sSteps.getDataRange().getValues();
    let label = '';
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === cleanStp && String(rows[i][1] || '').trim() === cleanOid) {
        sSteps.getRange(i + 1, 5).setValue(Boolean(done));
        label = String(rows[i][3] || cleanStp);
        break;
      }
    }
    if (!label) throw new Error('Langkah kerja tidak ditemukan.');

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOid, 'UPDATE LANGKAH PROGRES', (done ? '[Selesai] ' : '[Proses] ') + label);
    }
    return { success: true };
  });
}

/**
 * Tambah komentar / kendala pada pekerjaan (Scope_Comments + sinkron comment_count di Order_Scopes)
 */
function addScopeCommentMenu5GAS(token, orderId, scopeId, message) {
  const session = getSessionFromToken(token);
  const cleanOid = String(orderId || '').trim();
  const cleanSid = String(scopeId || '').trim();
  const cleanMsg = String(message || '').trim();
  if (!cleanOid || !cleanSid || !cleanMsg) throw new Error('Isi komentar / kendala terlebih dahulu.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    ensureMenu5Sheets_(masterSS, detailSS);

    const sComments = detailSS.getSheetByName('Scope_Comments');
    const commentId = 'CMT-' + Date.now() + '-' + Math.floor(Math.random() * 100);
    const actor = String(session.namaNotaris || session.nama || session.username || 'User') + (session.isOwner ? ' (Owner)' : '');
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm');
    sComments.appendRow([commentId, cleanOid, cleanSid, actor, cleanMsg, nowStr]);

    // Update comment_count di Order_Scopes
    const sScopes = detailSS.getSheetByName('Order_Scopes');
    let totalCount = 1;
    if (sScopes && sScopes.getLastRow() > 1) {
      const cRows = sComments.getDataRange().getValues();
      totalCount = 0;
      for (let k = 1; k < cRows.length; k++) {
        if (String(cRows[k][2] || '').trim() === cleanSid) totalCount++;
      }
      const scRows = sScopes.getDataRange().getValues();
      for (let i = 1; i < scRows.length; i++) {
        if (String(scRows[i][0] || '').trim() === cleanSid && String(scRows[i][1] || '').trim() === cleanOid) {
          sScopes.getRange(i + 1, 12).setValue(totalCount);
          break;
        }
      }
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(session, cleanOid, 'KOMENTAR / KENDALA', cleanMsg.slice(0, 120));
    }
    return {
      success: true,
      commentCount: totalCount,
      comment: { commentId: commentId, orderId: cleanOid, scopeId: cleanSid, actor: actor, message: cleanMsg, createdAt: nowStr }
    };
  });
}

/**
 * Simpan batch perubahan langkah kerja (tambah, centang, hapus draft) untuk 1 scope_id
 * dalam satu kunci runWithLock() + 1 entri Activity_Logs.
 */
function saveScopeStepsBatchMenu5GAS(token, orderId, scopeId, stepsPayload) {
  const session = getSessionFromToken(token);
  const perms = session.permissions || {};
  const canUpdate = session.isOwner || Boolean(perms.isPicProgress) || Boolean(perms.actions && perms.actions.canEdit);
  if (!canUpdate) throw new Error('Anda tidak memiliki izin menyimpan perubahan langkah kerja.');

  const cleanOid = String(orderId || '').trim();
  const cleanSid = String(scopeId || '').trim();
  if (!cleanOid || !cleanSid) throw new Error('Data order/pekerjaan tidak valid.');

  return runWithLock(function() {
    const masterSS = SpreadsheetApp.openById(session.dbMasterId);
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    ensureMenu5Sheets_(masterSS, detailSS);

    const sSteps = detailSS.getSheetByName('Notary_Steps');
    const header = ['step_id', 'order_id', 'step_order', 'label', 'done', 'scope_id'];
    const kept = [header];
    if (sSteps.getLastRow() > 1) {
      const existing = sSteps.getDataRange().getValues();
      for (let i = 1; i < existing.length; i++) {
        const r = existing[i];
        if (String(r[1] || '').trim() === cleanOid && String(r[5] || '').trim() === cleanSid) continue;
        kept.push([r[0] || '', r[1] || '', r[2] || i, r[3] || '', r[4] === true || String(r[4]).toLowerCase() === 'true', r[5] || '']);
      }
    }

    const incoming = Array.isArray(stepsPayload) ? stepsPayload : [];
    const savedSteps = [];
    incoming.forEach(function(st, idx) {
      const lbl = String((st && st.label) || '').trim();
      if (!lbl) return;
      const stId = (st && st.stepId && !String(st.stepId).startsWith('DRAFT-'))
        ? String(st.stepId)
        : ('STP-' + Date.now() + '-' + idx);
      const isDone = Boolean(st && st.done);
      kept.push([stId, cleanOid, idx + 1, lbl, isDone, cleanSid]);
      savedSteps.push({ stepId: stId, orderId: cleanOid, stepOrder: idx + 1, label: lbl, done: isDone, scopeId: cleanSid });
    });

    sSteps.clearContents();
    if (kept.length > 0) {
      sSteps.getRange(1, 1, kept.length, 6).setValues(kept);
    }

    // Sinkronisasi otomatis status pekerjaan di Order_Scopes (Menu 2 Pantau Progres)
    const doneCnt = savedSteps.filter(x => x.done).length;
    const totalCnt = savedSteps.length;
    let updatedScopeStatus = '';
    const sScopesSync = detailSS.getSheetByName('Order_Scopes');
    if (sScopesSync && sScopesSync.getLastRow() > 1 && totalCnt > 0) {
      const scVals = sScopesSync.getRange(1, 1, sScopesSync.getLastRow(), Math.max(6, sScopesSync.getLastColumn())).getValues();
      for (let si = 1; si < scVals.length; si++) {
        if (String(scVals[si][0] || '').trim() === cleanSid && String(scVals[si][1] || '').trim() === cleanOid) {
          const curSt = String(scVals[si][5] || 'belum').toLowerCase();
          if (doneCnt === totalCnt) {
            updatedScopeStatus = 'selesai';
          } else if (curSt !== 'kendala') {
            updatedScopeStatus = 'proses';
          } else {
            updatedScopeStatus = curSt;
          }
          if (updatedScopeStatus && updatedScopeStatus !== curSt) {
            sScopesSync.getRange(si + 1, 6).setValue(updatedScopeStatus);
          }
          break;
        }
      }
    }

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(
        session,
        cleanOid,
        'SIMPAN LANGKAH PROGRES',
        'Batch ' + totalCnt + ' langkah (' + doneCnt + ' selesai) pada scope ' + cleanSid +
        (updatedScopeStatus ? (' — Status otomatis: ' + updatedScopeStatus) : '')
      );
    }
    return {
      success: true,
      steps: savedSteps,
      scopeStatus: updatedScopeStatus,
      message: totalCnt + ' langkah kerja disimpan (' + doneCnt + '/' + totalCnt + ' selesai)' + (updatedScopeStatus ? ' • Status: ' + updatedScopeStatus : '') + '.'
    };
  });
}


/**
 * Toggle status Ada Kendala & catatan kendala dari Menu 5 (Pekerjaan & Progres).
 * Jika hasIssue = true, status scope menjadi 'kendala', catatan kendala tersimpan di kolom note,
 * dan langkah yang sudah tercentang selesai otomatis dibuka kembali (unchecked) agar terpantau di Menu 2.
 */
function toggleScopeKendalaMenu5GAS(token, orderId, scopeId, hasIssue, issueNote) {
  const session = getSessionFromToken(token);
  const oid = String(orderId || '').trim();
  const sid = String(scopeId || '').trim();
  if (!oid || !sid) throw new Error('Order atau pekerjaan tidak valid.');
  const flagIssue = Boolean(hasIssue);
  const noteText = String(issueNote || '').trim();

  return runWithLock(function() {
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const sScopes = detailSS.getSheetByName('Order_Scopes');
    if (!sScopes || sScopes.getLastRow() <= 1) throw new Error('Sheet Order_Scopes tidak ditemukan.');

    let scopeStepRows = [];
    const sSteps = detailSS.getSheetByName('Notary_Steps');
    if (sSteps && sSteps.getLastRow() > 1) {
      const stVals = sSteps.getDataRange().getValues();
      for (let i = 1; i < stVals.length; i++) {
        if (String(stVals[i][1] || '').trim() === oid && String(stVals[i][5] || '').trim() === sid) {
          scopeStepRows.push(i + 1);
          if (flagIssue && (String(stVals[i][4]).toLowerCase() === 'true' || stVals[i][4] === true)) {
            sSteps.getRange(i + 1, 5).setValue(false);
          }
        }
      }
    }

    const scVals = sScopes.getDataRange().getValues();
    let scopeName = sid;
    let found = false;
    let nextStatus = flagIssue ? 'kendala' : (scopeStepRows.length > 0 ? 'proses' : 'belum');
    for (let i = 1; i < scVals.length; i++) {
      if (String(scVals[i][0] || '').trim() === sid && String(scVals[i][1] || '').trim() === oid) {
        scopeName = String(scVals[i][3] || sid);
        sScopes.getRange(i + 1, 6).setValue(nextStatus);
        if (flagIssue) {
          sScopes.getRange(i + 1, 9).setValue(noteText || 'Ada kendala (dilaporkan PIC).');
        } else if (noteText) {
          sScopes.getRange(i + 1, 9).setValue(noteText);
        }
        found = true;
        break;
      }
    }
    if (!found) throw new Error('Pekerjaan tidak ditemukan.');

    if (typeof appendActivityLog_ === 'function') {
      appendActivityLog_(
        session,
        oid,
        flagIssue ? 'Kendala Pekerjaan (Menu 5)' : 'Kendala Selesai (Menu 5)',
        scopeName + (flagIssue ? (' — Kendala: ' + (noteText || '-')) : ' — Status dikembalikan ke ' + nextStatus)
      );
    }

    return {
      success: true,
      status: nextStatus,
      note: flagIssue ? (noteText || 'Ada kendala (dilaporkan PIC).') : noteText,
      uncheckedSteps: flagIssue ? scopeStepRows.length : 0,
      message: flagIssue
        ? ('Kendala pada "' + scopeName + '" disimpan & langsung tampil di Menu 2.')
        : ('Status kendala pada "' + scopeName + '" dicabut.')
    };
  });
}
