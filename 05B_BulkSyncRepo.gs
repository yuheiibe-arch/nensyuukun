/**
 * ============================================================================
 * 05B_BulkSyncRepo.gs : 高速一括台帳転記・履歴一括記録・移行シート計算済刻印
 * 対象システム        : 年収くん（05_ContractRepo.gs から分離・300行上限厳守）
 * 設計鉄則            : 1ファイル200行以内 / 89名一括保存のタイムアウト完全回避
 * ============================================================================
 */

function saveBulkContractRecords(fiscalYear, records, opts) {
  const fy = Number(fiscalYear) || 2027;
  const list = Array.isArray(records) ? records : [];
  const opt = opts || {};
  const onlyAppendNew = !!opt.onlyAppendNew;
  const writeBackMig = !!opt.writeBackMigration;

  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh) throw new Error(`シート「${fy}年度」が見つかりません。`);

  const existing = loadYearContracts(fy);
  const hitByMed = {}, hitByName = {};
  existing.forEach(r => {
    const m = String(r['医籍番号'] || '').trim(), n = normalizeRepoName_(r['医師名']);
    if (m) hitByMed[m] = r;
    if (n) hitByName[n] = r;
  });

  const prevRef = getPreviousYearReferenceMap(fy);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  const appendRows = [], updateEntries = [], historyBatch = [], stampedDoctors = [];
  let skippedCount = 0;

  list.forEach(p => {
    const prof = p.profile || {}, inp = p.calcInput || {}, res = p.calcResult || {};
    const name = String(prof.name || '').trim();
    if (!name) return;
    const medNo = String(prof.medNo || '').trim(), normName = normalizeRepoName_(name);
    const matched = (medNo && hitByMed[medNo]) || hitByName[normName] || null;

    if (onlyAppendNew && matched && Number(matched['確定提示年収']) > 0) {
      skippedCount++;
      stampedDoctors.push({ medNo: medNo, normName: normName, status: matched['ステータス'] || `${fy}年度年収計算済` });
      return;
    }

    const prevInfo = (medNo && prevRef.byMedNo[medNo]) || prevRef.byNormName[normName] || null;
    const prevBaseWage = Number(inp.prevBaseWage) || (prevInfo ? prevInfo.prevBaseWage : 0) || '';
    const diffPrev = (prevInfo && prevInfo.prevAnnualTeiji > 0 && res.annualTeiji > 0)
      ? (Number(res.annualTeiji) - Number(prevInfo.prevAnnualTeiji)) : '';
    const startDate = p.startDate || `${fy}/04/01`;
    const prevPdfUrl = matched ? String(matched['年収計算PDF'] || '').trim() : '';
    const rowStatus = prevPdfUrl ? `${fy}年度年収計算・PDF保存済` : `${fy}年度年収計算済`;

    const rowArr = buildYearRowArray_({
      medNo: medNo, jinjerNo: String(prof.jinjerNo || '').trim(), name: name,
      kana: String(prof.kana || '').trim(), specialty: String(prof.specialty || '').trim(),
      birthDate: String(prof.birthDate || '').trim(), gradYear: prof.gradYear || '',
      hireDate: String(prof.hireDate || '').trim(), mainClinic: String(prof.mainClinic || '').trim(),
      isManager: !!inp.isManager, workHoliday: !!inp.workHoliday, workNenmatsu: !!inp.workNenmatsu,
      weekHours: res.weekHours ?? '', shiftText: String(p.shiftText || '').trim(),
      shiftBreakText: String(p.shiftBreakText || p.shiftText || '').trim(),
      prevBaseWage: prevBaseWage, evalRank: String(inp.evalRank || '').trim(),
      teisho: inp.teisho ?? '', evalRaise: inp.evalRaise ?? '',
      baseWage: inp.baseWage || '', shinryoTarget: !!inp.shinryoTarget,
      annualTeiji: res.annualTeiji ?? '', monthlyTotal: res.monthlyTotal ?? '',
      monthlyKihon: res.monthlyKihon ?? '', monthlyUchi: res.monthlyUchi ?? '',
      monthlyYaku: res.monthlyYaku ?? '', monthlyKasan: res.monthlyKasan ?? '',
      annualRiron: res.annualRiron ?? '', avgHourly: res.avgHourly ?? '',
      yearHours: res.yearHours ?? '', diffPrev: diffPrev, startDate: startDate,
      sourceTab: p.sourceTab || '移行シート一括', status: rowStatus,
      pdfUrl: prevPdfUrl, updatedAt: nowStr
    });

    if (matched && matched.rowIndex > 0) {
      updateEntries.push({ rowIndex: matched.rowIndex, values: rowArr });
    } else {
      appendRows.push(rowArr);
      const stub = { rowIndex: -1, '医籍番号': medNo, '医師名': name, '確定提示年収': res.annualTeiji || 0 };
      if (medNo) hitByMed[medNo] = stub;
      hitByName[normName] = stub;
    }

    stampedDoctors.push({ medNo: medNo, normName: normName, status: rowStatus });
    historyBatch.push({
      medNo: medNo, name: name, version: 1, reason: p.changeReason || '移行シート一括転記',
      startDate: startDate, baseWage: inp.baseWage || '', weekHours: res.weekHours || 0,
      annualTeiji: res.annualTeiji || 0, monthlyTotal: res.monthlyTotal || 0, avgHourly: res.avgHourly || 0,
      inputJson: JSON.stringify({ profile: prof, calcInput: inp }), resultJson: JSON.stringify(res),
      actor: actor, createdAt: nowStr
    });
  });

  updateEntries.forEach(u => sh.getRange(u.rowIndex, 1, 1, YEAR_SHEET_HEADERS.length).setValues([u.values]));
  if (appendRows.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, YEAR_SHEET_HEADERS.length).setValues(appendRows);
  }
  if (updateEntries.length > 0 || appendRows.length > 0) {
    formatYearSheetStandard(sh);
    appendBulkHistoryLogs_(ss, fy, historyBatch);
  }

  let migStamped = 0;
  if (writeBackMig && stampedDoctors.length > 0) {
    migStamped = stampMigrationSheetCalcStatus_(fy, stampedDoctors, nowStr);
  }

  return {
    ok: true,
    savedCount: appendRows.length + updateEntries.length,
    skippedCount: skippedCount,
    migStampedCount: migStamped
  };
}

/** 移行シート右端の「年収くん計算状況」列へ「2027年度年収計算済」を一括記録 */
function stampMigrationSheetCalcStatus_(fy, stampedDoctors, nowStr) {
  try {
    const cfg = getSystemConfig();
    const migId = (cfg['移行シート'] && cfg['移行シート'].id) || '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k';
    const migSs = SpreadsheetApp.openById(migId);
    const sh = migSs.getSheets().find(s => !s.isSheetHidden() && s.getName().indexOf('常勤') !== -1 && s.getName().indexOf(String(fy)) !== -1);
    if (!sh || sh.getLastRow() < 2) return 0;

    const lastR = sh.getLastRow(), lastC = sh.getLastColumn();
    const vals = sh.getRange(1, 1, lastR, lastC).getDisplayValues();
    const h = vals[0].map(c => String(c || '').replace(/\s+/g, ''));
    const iMed = h.findIndex(c => /^医籍/.test(c));
    const iName = h.findIndex(c => /^(医師名|氏名)$/.test(c));
    if (iName < 0) return 0;

    let iStamp = h.findIndex(c => /年収くん計算状況|年収計算ステータス/.test(c));
    if (iStamp < 0) {
      iStamp = lastC;
      sh.getRange(1, iStamp + 1).setValue('年収くん計算状況');
    }

    const byMed = {}, byName = {};
    stampedDoctors.forEach(d => {
      if (d.medNo) byMed[d.medNo.replace(/^0+/, '')] = d.status;
      if (d.normName) byName[d.normName] = d.status;
    });

    const colOut = sh.getRange(2, iStamp + 1, lastR - 1, 1).getValues();
    let cnt = 0;
    for (let r = 1; r < vals.length; r++) {
      const m = iMed >= 0 ? String(vals[r][iMed] || '').replace(/\D/g, '').replace(/^0+/, '') : '';
      const n = normalizeRepoName_(vals[r][iName]);
      const st = (m && byMed[m]) || byName[n];
      if (st) {
        colOut[r - 1][0] = `${st} (${nowStr})`;
        cnt++;
      }
    }
    if (cnt > 0) sh.getRange(2, iStamp + 1, lastR - 1, 1).setValues(colOut);
    return cnt;
  } catch (e) {
    return 0;
  }
}

function appendBulkHistoryLogs_(ss, fy, entries) {
  if (!entries || !entries.length) return;
  const sh = ss.getSheetByName(APP_CONST.SHEETS.HISTORY);
  if (!sh) return;

  const medSet = {}, nameSet = {};
  entries.forEach(h => { if (h.medNo) medSet[h.medNo] = h.startDate; nameSet[normalizeRepoName_(h.name)] = h.startDate; });

  const lastR = sh.getLastRow();
  if (lastR >= 2) {
    const vals = sh.getRange(2, 1, lastR - 1, 18).getValues();
    let changed = false;
    for (let i = 0; i < vals.length; i++) {
      if (Number(vals[i][1]) !== fy || vals[i][5] !== true) continue;
      const m = String(vals[i][2] || '').trim(), n = normalizeRepoName_(vals[i][3]);
      const stDate = (m && medSet[m]) || nameSet[n];
      if (stDate) {
        vals[i][5] = false;
        if (!vals[i][8]) vals[i][8] = stDate;
        changed = true;
      }
    }
    if (changed) sh.getRange(2, 1, vals.length, 18).setValues(vals);
  }

  const newRows = entries.map((h, idx) => [
    `HIST_${fy}_${Date.now()}_${idx}_${Math.floor(Math.random() * 900)}`,
    fy, h.medNo, h.name, h.version, true, h.reason,
    h.startDate, '', h.baseWage, h.weekHours, h.annualTeiji, h.monthlyTotal,
    h.avgHourly, h.inputJson, h.resultJson, h.actor, h.createdAt
  ]);
  sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 18).setValues(newRows);
  applyStandardLeftFormat(sh);
}