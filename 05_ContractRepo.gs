/**
 * ============================================================================
 * 05_ContractRepo.gs : 年度別契約シート・高速一括バッチ転記・計算済ステータス刻印
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル265行以内 / ループ内シートI/O全廃によるタイムアウト根絶
 * ============================================================================
 */

function loadYearContracts(fiscalYear) {
  const fy = Number(fiscalYear) || 2027;
  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh || sh.getLastRow() < 2) return [];

  const lastR = sh.getLastRow();
  const lastC = Math.max(YEAR_SHEET_HEADERS.length, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastC).getValues()[0].map(h => String(h || '').trim());
  const rows = sh.getRange(2, 1, lastR - 1, lastC).getValues();

  return rows.map((row, idx) => {
    const obj = { rowIndex: idx + 2, fiscalYear: fy };
    headers.forEach((h, cIdx) => {
      if (h) obj[h] = serializeSheetCell_(row[cIdx]);
    });
    return obj;
  }).filter(item => String(item['医師名'] || '').trim() !== '');
}

function serializeSheetCell_(val) {
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    const hasTime = val.getHours() !== 0 || val.getMinutes() !== 0 || val.getSeconds() !== 0;
    return Utilities.formatDate(val, 'Asia/Tokyo', hasTime ? 'yyyy/MM/dd HH:mm' : 'yyyy/MM/dd');
  }
  return (val === null || val === undefined) ? '' : val;
}

function normalizeRepoMedNo_(v) {
  const s = String(v === null || v === undefined ? '' : v).normalize('NFKC').replace(/\.0+$/, '').replace(/\D/g, '').trim();
  return s.replace(/^0+/, '') || s;
}

function getPreviousYearReferenceMap(targetFiscalYear, optPrevList) {
  const prevFy = Number(targetFiscalYear) - 1;
  const prevList = Array.isArray(optPrevList) ? optPrevList : loadYearContracts(prevFy);
  const byMedNo = {}, byNormName = {};

  prevList.forEach(item => {
    const rawMed = String(item['医籍番号'] || '').trim();
    const normMed = normalizeRepoMedNo_(rawMed);
    const normName = normalizeRepoName_(item['医師名']);
    const refData = {
      prevFiscalYear: prevFy,
      prevBaseWage: Number(item['基本時給']) || 0,
      prevAnnualTeiji: Number(item['確定提示年収']) || 0,
      prevMonthlyTotal: Number(item['月給総額']) || 0,
      prevWeekHours: Number(item['週労働時間']) || 0,
      prevGradYear: Number(item['医師免許取得年']) || '',
      prevBirthDate: String(item['生年月日'] || '').trim(),
      prevKana: String(item['フリガナ'] || '').trim(),
      prevShinryo: String(item['診療報酬改定加算対象'] || '').trim(),
      prevShiftText: String(item['勤務備考（休憩あり）'] || item['勤務備考'] || '').trim(),
      prevMainClinic: String(item['主務拠点'] || '').trim()
    };
    if (rawMed) byMedNo[rawMed] = refData;
    if (normMed) byMedNo[normMed] = refData;
    if (normName) byNormName[normName] = refData;
  });

  return { prevFiscalYear: prevFy, byMedNo: byMedNo, byNormName: byNormName };
}

function ensureLaborLinkColumn_(sh) {
  const lastC = Math.max(YEAR_SHEET_HEADERS.length, sh.getLastColumn());
  const headers = sh.getRange(1, 1, 1, lastC).getValues()[0].map(h => String(h || '').trim());
  let idx = headers.indexOf('労務連携');
  if (idx === -1) {
    idx = lastC;
    sh.getRange(1, idx + 1).setValue('労務連携');
    if (typeof styleHeaderRow_ === 'function') styleHeaderRow_(sh, idx + 1);
  }
  return idx + 1;
}

function buildPayloadRowAndHist_(fy, p, matchedRow, prevRef, actor, nowStr) {
  const prof = p.profile || {}, inp = p.calcInput || {}, res = p.calcResult || {};
  const name = String(prof.name || '').trim();
  const medNo = String(prof.medNo || '').replace(/\.0+$/, '').trim();
  const normMed = normalizeRepoMedNo_(medNo);
  const normName = normalizeRepoName_(name);
  const prevInfo = (medNo && prevRef.byMedNo[medNo]) || (normMed && prevRef.byMedNo[normMed]) || prevRef.byNormName[normName] || null;

  const prevBaseWage = Number(inp.prevBaseWage) || (prevInfo ? prevInfo.prevBaseWage : 0) || '';
  const diffPrev = (prevInfo && prevInfo.prevAnnualTeiji > 0 && res.annualTeiji > 0)
    ? (Number(res.annualTeiji) - Number(prevInfo.prevAnnualTeiji)) : '';
  const startDate = p.startDate || `${fy}/04/01`;
  const nextVersion = matchedRow ? (Number(String(matchedRow['参照元タブ名'] || '').replace(/\D/g, '')) || 1) + 1 : 1;

  // 金額・シフトに変更がなく既にPDFリンクがある場合はPDF保存済ステータスを維持
  const sameContent = matchedRow &&
    Number(matchedRow['確定提示年収']) === Number(res.annualTeiji) &&
    String(matchedRow['勤務備考'] || '').trim() === String(p.shiftText || '').trim();
  const existingPdf = (sameContent && matchedRow && String(matchedRow['年収計算PDF'] || '').indexOf('http') === 0)
    ? String(matchedRow['年収計算PDF'])
    : '';
  const defaultStatus = existingPdf ? `${fy}年度計算・PDF保存済` : `${fy}年度年収計算済`;
  const finalStatus = (p.status && p.status.indexOf('期中変更') !== -1) ? p.status : defaultStatus;

  const rowValues = buildYearRowArray_({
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
    sourceTab: p.sourceTab || `v${nextVersion}`, status: finalStatus,
    pdfUrl: existingPdf, updatedAt: nowStr
  });

  const histEntry = {
    medNo: medNo, name: name, version: nextVersion,
    reason: p.changeReason || '契約更新・試算保存', startDate: startDate,
    baseWage: inp.baseWage || '', weekHours: res.weekHours || 0,
    annualTeiji: res.annualTeiji || 0, monthlyTotal: res.monthlyTotal || 0, avgHourly: res.avgHourly || 0,
    inputJson: JSON.stringify({ profile: prof, calcInput: inp, shiftText: p.shiftText || '' }),
    resultJson: JSON.stringify(res), actor: actor, createdAt: nowStr
  };
  return { rowValues: rowValues, histEntry: histEntry, nextVersion: nextVersion };
}

function saveSingleContractRecord(fiscalYear, payload) {
  const fy = Number(fiscalYear) || 2027;
  const p = payload || {};
  const name = String((p.profile || {}).name || '').trim();
  if (!name) throw new Error('医師名が指定されていません。');

  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh) throw new Error(`シート「${fy}年度」が見つかりません。`);

  const medNo = normalizeRepoMedNo_((p.profile || {}).medNo);
  const normName = normalizeRepoName_(name);
  const existingRows = loadYearContracts(fy);
  const matched = existingRows.find(r =>
    (medNo && normalizeRepoMedNo_(r['医籍番号']) === medNo) || normalizeRepoName_(r['医師名']) === normName
  ) || null;

  if (p.skipIfExists && matched && Number(matched['確定提示年収']) > 0) {
    return { ok: true, skipped: true, rowIndex: matched.rowIndex };
  }

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  const built = buildPayloadRowAndHist_(fy, p, matched, getPreviousYearReferenceMap(fy), actor, nowStr);

  const targetRowNum = matched ? matched.rowIndex : (sh.getLastRow() + 1);
  sh.getRange(targetRowNum, 1, 1, YEAR_SHEET_HEADERS.length).setValues([built.rowValues]);
  if (p.laborSyncStatus !== undefined) {
    const laborCol = ensureLaborLinkColumn_(sh);
    sh.getRange(targetRowNum, laborCol).setValue(String(p.laborSyncStatus || '未連携'));
  }
  formatYearSheetStandard(sh);
  appendHistoryLogEntriesBatch_(ss, fy, [built.histEntry]);

  return { ok: true, skipped: false, rowIndex: targetRowNum, version: built.nextVersion, updatedAt: nowStr };
}

/** 一括高速保存（追加保護モードも上書きモードも一括I/Oで数秒以内に完了） */
function saveBulkContractRecords(fiscalYear, records, opts) {
  const fy = Number(fiscalYear) || 2027;
  const list = Array.isArray(records) ? records : [];
  const onlyAppendNew = !!(opts && opts.onlyAppendNew);

  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh) throw new Error(`シート「${fy}年度」が見つかりません。`);

  const existing = loadYearContracts(fy);
  const byMed = {}, byName = {};
  existing.forEach(r => {
    const m = normalizeRepoMedNo_(r['医籍番号']), n = normalizeRepoName_(r['医師名']);
    if (m) byMed[m] = r;
    if (n) byName[n] = r;
  });

  const prevRef = getPreviousYearReferenceMap(fy);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  const appendRows = [], overwriteTasks = [], histList = [];
  let savedCount = 0, skippedCount = 0;

  list.forEach(p => {
    const prof = p.profile || {};
    const name = String(prof.name || '').trim();
    if (!name) return;
    const normMed = normalizeRepoMedNo_(prof.medNo), normName = normalizeRepoName_(name);
    const matched = (normMed && byMed[normMed]) || byName[normName] || null;

    if (matched && onlyAppendNew && Number(matched['確定提示年収']) > 0) {
      skippedCount++;
      return;
    }

    const built = buildPayloadRowAndHist_(fy, p, matched, prevRef, actor, nowStr);
    if (matched) {
      overwriteTasks.push({ rowIndex: matched.rowIndex, values: built.rowValues });
    } else {
      appendRows.push(built.rowValues);
      if (normMed) byMed[normMed] = { rowIndex: -1, '確定提示年収': built.histEntry.annualTeiji };
      byName[normName] = { rowIndex: -1, '確定提示年収': built.histEntry.annualTeiji };
    }
    histList.push(built.histEntry);
    savedCount++;
  });

  overwriteTasks.forEach(t => {
    sh.getRange(t.rowIndex, 1, 1, YEAR_SHEET_HEADERS.length).setValues([t.values]);
  });
  if (appendRows.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, YEAR_SHEET_HEADERS.length).setValues(appendRows);
  }
  if (savedCount > 0) {
    formatYearSheetStandard(sh);
    appendHistoryLogEntriesBatch_(ss, fy, histList);
  }
  return { ok: true, savedCount: savedCount, skippedCount: skippedCount };
}

function buildYearRowArray_(d) {
  return [
    d.medNo, d.jinjerNo, d.name, d.kana, d.specialty, d.birthDate, d.gradYear, d.hireDate,
    d.mainClinic, d.isManager ? '管理' : '',
    d.workHoliday ? 'あり' : 'なし', d.workNenmatsu ? 'あり' : 'なし',
    d.weekHours, d.shiftText, d.shiftBreakText,
    d.prevBaseWage, d.evalRank, d.teisho, d.evalRaise, d.baseWage,
    d.shinryoTarget ? '対象' : '対象外',
    d.annualTeiji, d.monthlyTotal, d.monthlyKihon, d.monthlyUchi,
    d.monthlyYaku, d.monthlyKasan, d.annualRiron, d.avgHourly,
    d.yearHours, d.diffPrev,
    d.startDate, d.sourceTab, d.status, d.pdfUrl, d.updatedAt
  ];
}

function appendHistoryLogEntriesBatch_(ss, fy, entries) {
  if (!entries || !entries.length) return;
  const sh = ss.getSheetByName(APP_CONST.SHEETS.HISTORY);
  if (!sh) return;

  const targetKeys = {};
  entries.forEach(h => {
    const m = normalizeRepoMedNo_(h.medNo), n = normalizeRepoName_(h.name);
    if (m) targetKeys['M_' + m] = h.startDate;
    if (n) targetKeys['N_' + n] = h.startDate;
  });

  const lastR = sh.getLastRow();
  if (lastR >= 2) {
    const vals = sh.getRange(2, 1, lastR - 1, 18).getValues();
    let changed = false;
    for (let i = 0; i < vals.length; i++) {
      if (Number(vals[i][1]) !== fy || vals[i][5] !== true) continue;
      const mKey = 'M_' + normalizeRepoMedNo_(vals[i][2]);
      const nKey = 'N_' + normalizeRepoName_(vals[i][3]);
      const hitStart = targetKeys[mKey] || targetKeys[nKey];
      if (hitStart) {
        vals[i][5] = false;
        if (!vals[i][8]) vals[i][8] = hitStart;
        changed = true;
      }
    }
    if (changed) sh.getRange(2, 1, vals.length, 18).setValues(vals);
  }

  const baseNow = Date.now();
  const newRows = entries.map((h, idx) => [
    `HIST_${fy}_${baseNow}_${idx}_${Math.floor(Math.random() * 900 + 100)}`,
    fy, h.medNo, h.name, h.version, true, h.reason,
    h.startDate, '', h.baseWage, h.weekHours, h.annualTeiji, h.monthlyTotal,
    h.avgHourly, h.inputJson, h.resultJson, h.actor, h.createdAt
  ]);
  sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 18).setValues(newRows);
  applyStandardLeftFormat(sh);
}

function normalizeRepoName_(raw) {
  return String(raw || '').normalize('NFKC').replace(/^[●★◎▼\s]+/, '').replace(/\s+/g, '').trim();
}