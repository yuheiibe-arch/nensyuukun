/**
 * ============================================================================
 * 05_ContractRepo.gs : 年度別契約シート・前年度引用・契約履歴DB保存モジュール
 * 対象システム       : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則           : 1ファイル300行以内 / 全セル「左詰め」統一 / Date型安全変換
 * ============================================================================
 */

/**
 * 指定年度シート（例: 2026, 2027）の全行データをJSON安全なオブジェクト配列で取得する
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

/** GAS google.script.run で null 化しないよう Date 型等を文字列へ安全変換 */
function serializeSheetCell_(val) {
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    const hasTime = val.getHours() !== 0 || val.getMinutes() !== 0 || val.getSeconds() !== 0;
    return Utilities.formatDate(val, 'Asia/Tokyo', hasTime ? 'yyyy/MM/dd HH:mm' : 'yyyy/MM/dd');
  }
  if (val === null || val === undefined) return '';
  return val;
}

/**
 * 前年度シート（例: fiscalYear=2027 なら 2026年度）から医籍番号・氏名キーで引用マップを構築
 */
function getPreviousYearReferenceMap(targetFiscalYear, optPrevList) {
  const prevFy = Number(targetFiscalYear) - 1;
  const prevList = Array.isArray(optPrevList) ? optPrevList : loadYearContracts(prevFy);
  const byMedNo = {};
  const byNormName = {};

  prevList.forEach(item => {
    const medNo = String(item['医籍番号'] || '').trim();
    const rawName = String(item['医師名'] || '').trim();
    const normName = normalizeRepoName_(rawName);
    const refData = {
      prevFiscalYear: prevFy,
      prevBaseWage: Number(item['基本時給']) || 0,
      prevAnnualTeiji: Number(item['確定提示年収']) || 0,
      prevMonthlyTotal: Number(item['月給総額']) || 0,
      prevWeekHours: Number(item['週労働時間']) || 0,
      prevShiftText: String(item['勤務備考（休憩あり）'] || item['勤務備考'] || '').trim(),
      prevMainClinic: String(item['主務拠点'] || '').trim()
    };
    if (medNo) byMedNo[medNo] = refData;
    if (normName) byNormName[normName] = refData;
  });

  return { prevFiscalYear: prevFy, byMedNo: byMedNo, byNormName: byNormName };
}

/**
 * 1名分の契約・計算結果を年度シート（UPSERT）および『契約履歴ログ』へ保存する
 */
function saveSingleContractRecord(fiscalYear, payload) {
  const fy = Number(fiscalYear) || 2027;
  const p = payload || {};
  const prof = p.profile || {};
  const inp = p.calcInput || {};
  const res = p.calcResult || {};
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
    ? (Number(res.annualTeiji) - Number(prevInfo.prevAnnualTeiji))
    : '';

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const actor = Session.getActiveUser().getEmail() || 'system';
  const startDate = p.startDate || `${fy}/04/01`;
  const status = p.status || '保存済';

  const existingRows = loadYearContracts(fy);
  const matchedIdx = existingRows.findIndex(r =>
    (medNo && String(r['医籍番号'] || '').trim() === medNo && String(r['医師名'] || '').trim() === name) ||
    normalizeRepoName_(r['医師名']) === normName
  );
  const nextVersion = matchedIdx >= 0 ? (Number(existingRows[matchedIdx]['版数']) || 1) + 1 : 1;

  const rowValues = buildYearRowArray_({
    medNo: medNo,
    jinjerNo: String(prof.jinjerNo || '').trim(),
    name: name,
    kana: String(prof.kana || '').trim(),
    specialty: String(prof.specialty || '').trim(),
    birthDate: String(prof.birthDate || '').trim(),
    gradYear: prof.gradYear || '',
    hireDate: String(prof.hireDate || '').trim(),
    mainClinic: String(prof.mainClinic || '').trim(),
    isManager: !!inp.isManager,
    workHoliday: !!inp.workHoliday,
    workNenmatsu: !!inp.workNenmatsu,
    weekHours: res.weekHours !== undefined ? res.weekHours : '',
    shiftText: String(p.shiftText || '').trim(),
    shiftBreakText: String(p.shiftBreakText || p.shiftText || '').trim(),
    prevBaseWage: prevBaseWage,
    evalRank: String(inp.evalRank || '').trim(),
    teisho: inp.teisho !== undefined && inp.teisho !== null ? inp.teisho : '',
    evalRaise: inp.evalRaise !== undefined && inp.evalRaise !== null ? inp.evalRaise : '',
    baseWage: inp.baseWage || '',
    shinryoTarget: !!inp.shinryoTarget,
    annualTeiji: res.annualTeiji !== undefined ? res.annualTeiji : '',
    monthlyTotal: res.monthlyTotal !== undefined ? res.monthlyTotal : '',
    monthlyKihon: res.monthlyKihon !== undefined ? res.monthlyKihon : '',
    monthlyUchi: res.monthlyUchi !== undefined ? res.monthlyUchi : '',
    monthlyYaku: res.monthlyYaku !== undefined ? res.monthlyYaku : '',
    monthlyKasan: res.monthlyKasan !== undefined ? res.monthlyKasan : '',
    annualRiron: res.annualRiron !== undefined ? res.annualRiron : '',
    avgHourly: res.avgHourly !== undefined ? res.avgHourly : '',
    yearHours: res.yearHours !== undefined ? res.yearHours : '',
    diffPrev: diffPrev,
    startDate: startDate,
    version: nextVersion,
    status: status,
    pdfUrl: matchedIdx >= 0 ? (existingRows[matchedIdx]['年収計算PDF'] || '') : '',
    updatedAt: nowStr
  });

  const targetRowNum = matchedIdx >= 0 ? existingRows[matchedIdx].rowIndex : (sh.getLastRow() + 1);
  sh.getRange(targetRowNum, 1, 1, YEAR_SHEET_HEADERS.length).setValues([rowValues]);
  formatYearSheetStandard(sh);

  appendHistoryLogEntry_(ss, fy, {
    medNo: medNo, name: name, version: nextVersion,
    reason: p.changeReason || '契約更新・試算保存',
    startDate: startDate, baseWage: inp.baseWage || '',
    weekHours: res.weekHours || 0, annualTeiji: res.annualTeiji || 0,
    monthlyTotal: res.monthlyTotal || 0, avgHourly: res.avgHourly || 0,
    inputJson: JSON.stringify({ profile: prof, calcInput: inp, shiftText: p.shiftText || '' }),
    resultJson: JSON.stringify(res), actor: actor, createdAt: nowStr
  });

  return { ok: true, rowIndex: targetRowNum, version: nextVersion, updatedAt: nowStr };
}

/** 一括年収計算モードからの複数件保存 */
function saveBulkContractRecords(fiscalYear, records) {
  const fy = Number(fiscalYear) || 2027;
  const list = Array.isArray(records) ? records : [];
  let savedCount = 0;
  list.forEach(item => {
    saveSingleContractRecord(fy, item);
    savedCount++;
  });
  return { ok: true, savedCount: savedCount };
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
    d.startDate, d.version, d.status, d.pdfUrl, d.updatedAt
  ];
}

function appendHistoryLogEntry_(ss, fy, h) {
  const sh = ss.getSheetByName(APP_CONST.SHEETS.HISTORY);
  if (!sh) return;
  const lastR = sh.getLastRow();

  if (lastR >= 2) {
    const vals = sh.getRange(2, 1, lastR - 1, 18).getValues();
    let changed = false;
    for (let i = 0; i < vals.length; i++) {
      const sameFy = Number(vals[i][1]) === fy;
      const sameDoc = (h.medNo && String(vals[i][2]).trim() === h.medNo) ||
                      normalizeRepoName_(vals[i][3]) === normalizeRepoName_(h.name);
      if (sameFy && sameDoc && vals[i][5] === true) {
        vals[i][5] = false;
        if (!vals[i][8]) vals[i][8] = h.startDate;
        changed = true;
      }
    }
    if (changed) sh.getRange(2, 1, vals.length, 18).setValues(vals);
  }

  sh.appendRow([
    `HIST_${fy}_${Date.now()}_${Math.floor(Math.random() * 1000)}`,
    fy, h.medNo, h.name, h.version, true, h.reason,
    h.startDate, '', h.baseWage, h.weekHours, h.annualTeiji, h.monthlyTotal,
    h.avgHourly, h.inputJson, h.resultJson, h.actor, h.createdAt
  ]);
  applyStandardLeftFormat(sh);
}

function normalizeRepoName_(raw) {
  return String(raw || '').normalize('NFKC').replace(/^[●★◎▼\s]+/, '').replace(/\s+/g, '').trim();
}