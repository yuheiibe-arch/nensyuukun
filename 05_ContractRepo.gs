/**
 * ============================================================================
 * 05_ContractRepo.gs : 年度別契約シート読込・単票保存（一括処理は05Bへ分離）
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル185行以内（300行上限厳守）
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

function getPreviousYearReferenceMap(targetFiscalYear, optPrevList) {
  const prevFy = Number(targetFiscalYear) - 1;
  const prevList = Array.isArray(optPrevList) ? optPrevList : loadYearContracts(prevFy);
  const byMedNo = {}, byNormName = {};

  prevList.forEach(item => {
    const medNo = String(item['医籍番号'] || '').trim();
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
    if (medNo) byMedNo[medNo] = refData;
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

function saveSingleContractRecord(fiscalYear, payload) {
  const fy = Number(fiscalYear) || 2027;
  const p = payload || {};
  const prof = p.profile || {}, inp = p.calcInput || {}, res = p.calcResult || {};
  const name = String(prof.name || '').trim();
  if (!name) throw new Error('医師名が指定されていません。');

  const ss = getHomeSpreadsheet();
  const sh = ss.getSheetByName(`${fy}年度`);
  if (!sh) throw new Error(`シート「${fy}年度」が見つかりません。`);

  const prevRef = getPreviousYearReferenceMap(fy);
  const medNo = String(prof.medNo || '').trim();
  const normName = normalizeRepoName_(name);
  const prevInfo = (medNo && prevRef.byMedNo[medNo]) || prevRef.byNormName[normName] || null;

  const prevBaseWage = Number(inp.prevBaseWage) || (prevInfo ? prevInfo.prevBaseWage : 0) || '';
  const diffPrev = (prevInfo && prevInfo.prevAnnualTeiji > 0 && res.annualTeiji > 0)
    ? (Number(res.annualTeiji) - Number(prevInfo.prevAnnualTeiji)) : '';

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  const startDate = p.startDate || `${fy}/04/01`;

  const existingRows = loadYearContracts(fy);
  const matchedIdx = existingRows.findIndex(r =>
    (medNo && String(r['医籍番号'] || '').trim() === medNo) ||
    normalizeRepoName_(r['医師名']) === normName
  );

  if (p.skipIfExists && matchedIdx >= 0) {
    return { ok: true, skipped: true, rowIndex: existingRows[matchedIdx].rowIndex };
  }

  const prevPdfUrl = matchedIdx >= 0 ? (existingRows[matchedIdx]['年収計算PDF'] || '') : '';
  const defaultStatus = prevPdfUrl ? `${fy}年度年収計算・PDF保存済` : `${fy}年度年収計算済`;
  const nextVersion = matchedIdx >= 0 ? (Number(String(existingRows[matchedIdx]['参照元タブ名'] || '').replace(/\D/g, '')) || 1) + 1 : 1;

  const rowValues = buildYearRowArray_({
    medNo: medNo, jinjerNo: String(prof.jinjerNo || '').trim(), name: name,
    kana: String(prof.kana || '').trim(), specialty: String(prof.specialty || '').trim(),
    birthDate: String(prof.birthDate || '').trim(), gradYear: prof.gradYear || '',
    hireDate: String(prof.hireDate || '').trim(), mainClinic: String(prof.mainClinic || '').trim(),
    isManager: !!inp.isManager, workHoliday: !!inp.workHoliday, workNenmatsu: !!inp.workNenmatsu,
    weekHours: res.weekHours !== undefined ? res.weekHours : '',
    shiftText: String(p.shiftText || '').trim(), shiftBreakText: String(p.shiftBreakText || p.shiftText || '').trim(),
    prevBaseWage: prevBaseWage, evalRank: String(inp.evalRank || '').trim(),
    teisho: inp.teisho !== undefined && inp.teisho !== null ? inp.teisho : '',
    evalRaise: inp.evalRaise !== undefined && inp.evalRaise !== null ? inp.evalRaise : '',
    baseWage: inp.baseWage || '', shinryoTarget: !!inp.shinryoTarget,
    annualTeiji: res.annualTeiji !== undefined ? res.annualTeiji : '',
    monthlyTotal: res.monthlyTotal !== undefined ? res.monthlyTotal : '',
    monthlyKihon: res.monthlyKihon !== undefined ? res.monthlyKihon : '',
    monthlyUchi: res.monthlyUchi !== undefined ? res.monthlyUchi : '',
    monthlyYaku: res.monthlyYaku !== undefined ? res.monthlyYaku : '',
    monthlyKasan: res.monthlyKasan !== undefined ? res.monthlyKasan : '',
    annualRiron: res.annualRiron !== undefined ? res.annualRiron : '',
    avgHourly: res.avgHourly !== undefined ? res.avgHourly : '',
    yearHours: res.yearHours !== undefined ? res.yearHours : '',
    diffPrev: diffPrev, startDate: startDate,
    sourceTab: p.sourceTab || `v${nextVersion}`,
    status: p.status || defaultStatus,
    pdfUrl: prevPdfUrl, updatedAt: nowStr
  });

  const targetRowNum = matchedIdx >= 0 ? existingRows[matchedIdx].rowIndex : (sh.getLastRow() + 1);
  sh.getRange(targetRowNum, 1, 1, YEAR_SHEET_HEADERS.length).setValues([rowValues]);
  if (p.laborSyncStatus !== undefined) {
    const laborCol = ensureLaborLinkColumn_(sh);
    sh.getRange(targetRowNum, laborCol).setValue(String(p.laborSyncStatus || '未連携'));
  }
  formatYearSheetStandard(sh);

  appendBulkHistoryLogs_(ss, fy, [{
    medNo: medNo, name: name, version: nextVersion,
    reason: p.changeReason || '契約更新・試算保存',
    startDate: startDate, baseWage: inp.baseWage || '',
    weekHours: res.weekHours || 0, annualTeiji: res.annualTeiji || 0,
    monthlyTotal: res.monthlyTotal || 0, avgHourly: res.avgHourly || 0,
    inputJson: JSON.stringify({ profile: prof, calcInput: inp, shiftText: p.shiftText || '' }),
    resultJson: JSON.stringify(res), actor: actor, createdAt: nowStr
  }]);

  return { ok: true, skipped: false, rowIndex: targetRowNum, version: nextVersion, updatedAt: nowStr };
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

function normalizeRepoName_(raw) {
  return String(raw || '').normalize('NFKC').replace(/^[●★◎▼\s]+/, '').replace(/\s+/g, '').trim();
}