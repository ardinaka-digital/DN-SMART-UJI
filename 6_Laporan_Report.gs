// =====================================================================
// FILE: 6_Laporan_Report.gs (URUTAN 9 / UPDATE 11)
// FUNGSI: Menu 6 — Laporan Bulanan PPAT & Notaris (Silaris)
//         Tarik & Centang Akta -> Input Detail Kolom Resmi -> Export .xlsx
// =====================================================================

function ensureReportSheetsMenu6_(detailSS) {
  let sPpat = detailSS.getSheetByName('Report_PPAT_Data');
  if (!sPpat) {
    sPpat = detailSS.insertSheet('Report_PPAT_Data');
    sPpat.getRange(1, 1, 1, 20).setValues([[
      'report_id', 'scope_id', 'order_id', 'periode', 'no_urut',
      'no_akta', 'tgl_akta', 'bentuk_perbuatan_hukum', 'pihak_mengalihkan', 'pihak_menerima',
      'jenis_nomor_hak', 'letak_tanah', 'luas_tanah', 'luas_bangunan', 'nilai_transaksi',
      'nop_sppt', 'njop', 'tgl_ssb', 'nilai_ssb', 'updated_at'
    ]]);
    sPpat.setFrozenRows(1);
  }
  let sNot = detailSS.getSheetByName('Report_Notaris_Data');
  if (!sNot) {
    sNot = detailSS.insertSheet('Report_Notaris_Data');
    sNot.getRange(1, 1, 1, 14).setValues([[
      'report_id', 'scope_id', 'order_id', 'periode', 'no_urut',
      'no_repertorium', 'tgl_akta', 'sifat_akta', 'nama_penghadap', 'jenis_dokumen',
      'nilai_biaya', 'status_lapor', 'keterangan', 'updated_at'
    ]]);
    sNot.setFrozenRows(1);
  }
  return { sPpat: sPpat, sNot: sNot };
}

function getMenu6WorkspaceDataGAS(token) {
  const session = getSessionFromToken(token);
  if (!session.isOwner) {
    const p = session.permissions || {};
    if (p.menus && p.menus.menu6 === false) {
      throw new Error('Akses Menu 6 (Laporan) tidak diizinkan untuk akun Anda.');
    }
  }

  const masterSS = SpreadsheetApp.openById(session.dbMasterId);
  const detailSS = SpreadsheetApp.openById(session.dbDetailId);
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const { sPpat, sNot } = ensureReportSheetsMenu6_(detailSS);

  const sOrders = masterSS.getSheetByName('Orders');
  const oRows = sOrders && sOrders.getLastRow() > 1 ? sOrders.getDataRange().getValues() : [];
  const ordersMap = {};
  for (let i = 1; i < oRows.length; i++) {
    const oid = String(oRows[i][0] || '').trim();
    if (!oid) continue;
    ordersMap[oid] = {
      orderId: oid,
      konsumen: String(oRows[i][1] || ''),
      kategoriTipe: String(oRows[i][2] || ''),
      bankNama: String(oRows[i][3] || ''),
      kategoriNama: String(oRows[i][6] || ''),
      tglAkad: (oRows[i][8] instanceof Date) ? Utilities.formatDate(oRows[i][8], tz, 'yyyy-MM-dd') : String(oRows[i][8] || ''),
      noAkad: String(oRows[i][9] || ''),
      noShgb: String(oRows[i][10] || ''),
      tglAkta: (oRows[i][12] instanceof Date) ? Utilities.formatDate(oRows[i][12], tz, 'yyyy-MM-dd') : String(oRows[i][12] || ''),
      noAkta: String(oRows[i][13] || ''),
      createdAt: (oRows[i][17] instanceof Date) ? Utilities.formatDate(oRows[i][17], tz, 'yyyy-MM-dd') : String(oRows[i][17] || '')
    };
  }

  // Saved PPAT & Notaris report rows keyed by scope_id
  const savedPpatMap = {};
  if (sPpat.getLastRow() > 1) {
    const pr = sPpat.getDataRange().getValues();
    for (let i = 1; i < pr.length; i++) {
      const sid = String(pr[i][1] || '').trim();
      if (!sid) continue;
      savedPpatMap[sid] = {
        reportId: String(pr[i][0] || ''),
        scopeId: sid,
        orderId: String(pr[i][2] || ''),
        periode: String(pr[i][3] || ''),
        noUrut: String(pr[i][4] || ''),
        noAkta: String(pr[i][5] || ''),
        tglAkta: (pr[i][6] instanceof Date) ? Utilities.formatDate(pr[i][6], tz, 'yyyy-MM-dd') : String(pr[i][6] || ''),
        bentukPerbuatan: String(pr[i][7] || ''),
        pihakMengalihkan: String(pr[i][8] || ''),
        pihakMenerima: String(pr[i][9] || ''),
        jenisNomorHak: String(pr[i][10] || ''),
        letakTanah: String(pr[i][11] || ''),
        luasTanah: String(pr[i][12] || ''),
        luasBangunan: String(pr[i][13] || ''),
        nilaiTransaksi: String(pr[i][14] || ''),
        nopSppt: String(pr[i][15] || ''),
        njop: String(pr[i][16] || ''),
        tglSsb: (pr[i][17] instanceof Date) ? Utilities.formatDate(pr[i][17], tz, 'yyyy-MM-dd') : String(pr[i][17] || ''),
        nilaiSsb: String(pr[i][18] || ''),
        updatedAt: String(pr[i][19] || '')
      };
    }
  }

  const savedNotMap = {};
  if (sNot.getLastRow() > 1) {
    const nr = sNot.getDataRange().getValues();
    for (let i = 1; i < nr.length; i++) {
      const sid = String(nr[i][1] || '').trim();
      if (!sid) continue;
      savedNotMap[sid] = {
        reportId: String(nr[i][0] || ''),
        scopeId: sid,
        orderId: String(nr[i][2] || ''),
        periode: String(nr[i][3] || ''),
        noUrut: String(nr[i][4] || ''),
        noRepertorium: String(nr[i][5] || ''),
        tglAkta: (nr[i][6] instanceof Date) ? Utilities.formatDate(nr[i][6], tz, 'yyyy-MM-dd') : String(nr[i][6] || ''),
        sifatAkta: String(nr[i][7] || ''),
        namaPenghadap: String(nr[i][8] || ''),
        jenisDokumen: String(nr[i][9] || ''),
        nilaiBiaya: String(nr[i][10] || ''),
        statusLapor: String(nr[i][11] || 'Belum'),
        keterangan: String(nr[i][12] || ''),
        updatedAt: String(nr[i][13] || '')
      };
    }
  }

  const sScopes = detailSS.getSheetByName('Order_Scopes');
  const scRows = sScopes && sScopes.getLastRow() > 1 ? sScopes.getDataRange().getValues() : [];
  const items = [];

  for (let i = 1; i < scRows.length; i++) {
    const r = scRows[i];
    const sid = String(r[0] || '').trim();
    const oid = String(r[1] || '').trim();
    if (!sid || !oid) continue;
    const rType = String(r[12] || '').trim().toUpperCase();
    if (rType === 'PERIZINAN' || !rType) continue;

    const ord = ordersMap[oid] || {};
    const regNum = r[15] !== undefined && r[15] !== null ? String(r[15]).trim() : '';
    const regPer = (typeof normalizePeriodCell_ === 'function')
      ? normalizePeriodCell_(r[16], rType, tz)
      : String(r[16] || '').trim();
    const repNo = r[17] !== undefined && r[17] !== null ? String(r[17]).trim() : '';
    const regDisplay = (regNum && typeof formatRegisterNumber_ === 'function')
      ? formatRegisterNumber_(rType, Number(regNum), regPer)
      : regNum;
    const periodYm = (ord.tglAkta || ord.tglAkad || ord.createdAt || '').slice(0, 7);

    items.push({
      scopeId: sid,
      orderId: oid,
      konsumen: ord.konsumen || '-',
      mitra: ord.kategoriNama || ord.kategoriTipe || '-',
      name: String(r[3] || ''),
      cost: Number(r[4] || 0),
      status: String(r[5] || 'belum'),
      regType: rType,
      regNumber: regNum,
      regPeriod: regPer,
      regDisplay: regDisplay,
      repertoriumNo: repNo,
      objekNote: String(r[14] || ord.noShgb || ''),
      tglAkta: ord.tglAkta || ord.tglAkad || ord.createdAt || '',
      periodeYm: periodYm,
      savedPpat: savedPpatMap[sid] || null,
      savedNot: savedNotMap[sid] || null
    });
  }

  return {
    success: true,
    items: items,
    namaNotaris: session.namaNotaris || session.nama || ''
  };
}

function saveReportRowsBatchMenu6GAS(token, reportType, rowsList) {
  const session = getSessionFromToken(token);
  if (!session.isOwner) {
    const p = session.permissions || {};
    if (p.menus && p.menus.menu6 === false) {
      throw new Error('Akses Menu 6 (Laporan) tidak diizinkan untuk akun Anda.');
    }
  }
  if (!Array.isArray(rowsList) || rowsList.length === 0) {
    throw new Error('Tidak ada baris laporan untuk disimpan.');
  }

  return runWithLock(function() {
    const detailSS = SpreadsheetApp.openById(session.dbDetailId);
    const { sPpat, sNot } = ensureReportSheetsMenu6_(detailSS);
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const nowTs = Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, HH:mm');
    const isPpat = String(reportType || '').toUpperCase() === 'PPAT';
    const sheet = isPpat ? sPpat : sNot;
    const cols = isPpat ? 20 : 14;

    const existing = sheet.getDataRange().getValues();
    const rowByScope = {};
    for (let i = 1; i < existing.length; i++) {
      const sid = String(existing[i][1] || '').trim();
      if (sid) rowByScope[sid] = i + 1;
    }

    const newBatch = [];
    let updated = 0;

    rowsList.forEach(function(d, idx) {
      const sid = String(d.scopeId || '').trim();
      if (!sid) return;
      const repId = String(d.reportId || ((isPpat ? 'RP-' : 'RN-') + Date.now() + '-' + idx));
      let arr;
      if (isPpat) {
        arr = [
          repId, sid, String(d.orderId || ''), String(d.periode || ''), String(d.noUrut || (idx + 1)),
          String(d.noAkta || ''), String(d.tglAkta || ''), String(d.bentukPerbuatan || ''), String(d.pihakMengalihkan || ''), String(d.pihakMenerima || ''),
          String(d.jenisNomorHak || ''), String(d.letakTanah || ''), String(d.luasTanah || ''), String(d.luasBangunan || ''), String(d.nilaiTransaksi || ''),
          String(d.nopSppt || ''), String(d.njop || ''), String(d.tglSsb || ''), String(d.nilaiSsb || ''), nowTs
        ];
      } else {
        arr = [
          repId, sid, String(d.orderId || ''), String(d.periode || ''), String(d.noUrut || (idx + 1)),
          String(d.noRepertorium || ''), String(d.tglAkta || ''), String(d.sifatAkta || ''), String(d.namaPenghadap || ''), String(d.jenisDokumen || ''),
          String(d.nilaiBiaya || ''), String(d.statusLapor || 'Belum'), String(d.keterangan || ''), nowTs
        ];
      }
      if (rowByScope[sid]) {
        sheet.getRange(rowByScope[sid], 1, 1, cols).setValues([arr]);
        updated++;
      } else {
        newBatch.push(arr);
      }
    });

    if (newBatch.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newBatch.length, cols).setValues(newBatch);
    }

    return {
      success: true,
      count: updated + newBatch.length,
      message: (updated + newBatch.length) + ' baris laporan ' + (isPpat ? 'PPAT' : 'Notaris') + ' berhasil disimpan.'
    };
  });
}
