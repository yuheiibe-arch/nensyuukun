/**
 * ============================================================================
 * 05B_IshiJohoUpdater.gs : 『医師情報』該当年度・該当行ピンポイント読取＆書換
 * 対象システム           : 年収くん（常勤医師 年収計算・契約管理システム）
 * 設計鉄則               : 1ファイル175行以内 / 確定実行まで外部シート一切変更なし
 * ============================================================================
 */

var ISHI_JOHO_DEFAULT_ID_ = '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA';

function resolveIshiJohoSsId_() {
  try {
    const cfg = getSystemConfig();
    const c = cfg['医師情報_常勤'] || cfg['医師情報'];
    if (c && c.id) return c.id;
  } catch (e) {}
  return ISHI_JOHO_DEFAULT_ID_;
}

function normIshiMedId_(v) {
  let s = String(v === null || v === undefined ? '' : v).normalize('NFKC').replace(/\s+/g, '').replace(/\.0+$/, '');
  if (/^\d+$/.test(s)) s = String(parseInt(s, 10));
  return s;
}

function normIshiDocName_(v) {
  return String(v || '').normalize('NFKC')
    .replace(/^[●★◎▼\s ]+/, '').replace(/(先生|医師)$/g, '').replace(/[\s ]+/g, '')
    .replace(/[髙]/g, '高').replace(/[﨑嵜]/g, '崎').replace(/[邊邉]/g, '辺')
    .replace(/[齋齊]/g, '斎').replace(/[澤]/g, '沢').replace(/[濱濵]/g, '浜').replace(/[惠]/g, '恵');
}

/** 読み取り専用：『医師情報』の「常勤YYYY年度」から対象医師の現在の勤務備考を取得 */
function getIshiJohoDoctorCurrentContract(fiscalYear, medNo, docName) {
  const fy = Number(fiscalYear) || 2026;
  const sheetName = `常勤${fy}年度`;
  const ss = SpreadsheetApp.openById(resolveIshiJohoSsId_());
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return { ok: false, sheetName: sheetName, message: `『医師情報』に「${sheetName}」が見つかりません` };

  const loc = locateIshiJohoDoctorRow_(sh, medNo, docName);
  if (!loc.found) {
    return { ok: false, sheetName: sheetName, message: `「${sheetName}」に対象医師（${docName}）の行が見つかりません` };
  }
  return {
    ok: true,
    sheetName: sheetName,
    rowIndex: loc.rowIndex,
    shiftText: loc.shiftText,
    shiftBreakText: loc.shiftBreakText || loc.shiftText,
    holiday: loc.holiday,
    newYear: loc.newYear
  };
}

function locateIshiJohoDoctorRow_(sh, medNo, docName) {
  const disp = sh.getDataRange().getDisplayValues();
  if (disp.length < 2) return { found: false };
  const headers = disp[0].map(h => String(h || '').trim());
  const iMed = headers.findIndex(h => h.indexOf('医籍番号') !== -1);
  const iName = headers.findIndex(h => h === '医師名' || h === '氏名');
  const iBiko = headers.findIndex(h => (h === '勤務備考' || h.indexOf('勤務備考') !== -1) && h.indexOf('休憩あり') === -1);
  const iBreak = headers.findIndex(h => h.indexOf('休憩あり') !== -1);
  const iHol = headers.findIndex(h => h === '祝日');
  const iNen = headers.findIndex(h => h === '年末年始');

  const tMed = normIshiMedId_(medNo);
  const tName = normIshiDocName_(docName);
  let hitRow = -1;

  for (let r = 1; r < disp.length; r++) {
    const rMed = iMed >= 0 ? normIshiMedId_(disp[r][iMed]) : '';
    const rName = iName >= 0 ? normIshiDocName_(disp[r][iName]) : '';
    if ((tMed && rMed && tMed === rMed) || (tName && rName && tName === rName)) {
      hitRow = r;
      break;
    }
  }
  if (hitRow === -1) return { found: false };

  return {
    found: true,
    rowIndex: hitRow + 1,
    headers: headers,
    colBiko: iBiko + 1,
    colBreak: iBreak + 1,
    oldRowDisp: disp[hitRow],
    shiftText: iBiko >= 0 ? String(disp[hitRow][iBiko] || '').trim() : '',
    shiftBreakText: iBreak >= 0 ? String(disp[hitRow][iBreak] || '').trim() : '',
    holiday: iHol >= 0 ? String(disp[hitRow][iHol] || '').trim() : '',
    newYear: iNen >= 0 ? String(disp[hitRow][iNen] || '').trim() : ''
  };
}

/** 13:00～15:00を跨ぐシフト行に (休憩13:00～15:00) を自動付与 */
function ensureShiftBreakAnnotation_(plainText) {
  if (!plainText) return '';
  return String(plainText).split(/\r?\n/).map(function(line) {
    if (line.indexOf('休憩13:00') !== -1 || /休憩なし|休憩無/.test(line)) return line;
    const m = line.match(/(\d{1,2})[:：](\d{2})\s*[～〜~\-]\s*(\d{1,2})[:：](\d{2})/);
    if (m && parseInt(m[1], 10) <= 13 && parseInt(m[3], 10) >= 15) {
      return line + ' (休憩13:00～15:00)';
    }
    return line;
  }).join('\n');
}

/**
 * 【最終確定ボタン専用】
 * 1. 『医師情報』の該当年度シート（常勤YYYY年度）の該当医師1行のみ、勤務備考・勤務備考（休憩あり）＋シフト展開列を更新
 * 2. 『医師情報』の「常勤勤怠YYYY」更新 ＆ カレンダーAPI通知を実行
 * 3. 『年収くん』の年度台帳・履歴ログ保存 ＆【期中変更】PDFを出力（ドライブ保存ON/OFF対応）
 */
function executeMidYearChangeAndSync(fiscalYear, payload) {
  const fy = Number(fiscalYear) || 2026;
  const p = payload || {};
  const prof = p.profile || {};
  const sheetName = `常勤${fy}年度`;

  const ishiSs = SpreadsheetApp.openById(resolveIshiJohoSsId_());
  const jokinSh = ishiSs.getSheetByName(sheetName);
  if (!jokinSh) throw new Error(`『医師情報』にシート「${sheetName}」が存在しません。`);

  const loc = locateIshiJohoDoctorRow_(jokinSh, prof.medNo, prof.name);
  if (!loc.found) throw new Error(`『医師情報』の「${sheetName}」に ${prof.name} 先生の行が見つかりません。`);
  if (loc.colBiko <= 0) throw new Error(`「${sheetName}」に「勤務備考」列が見つかりません。`);

  const plainShift = String(p.shiftText || '').replace(/\s*[\(（]休憩13:00[～〜~\-]15:00[\)）]/g, '').trim();
  const breakShift = String(p.shiftBreakText || '').trim() || ensureShiftBreakAnnotation_(plainShift);
  const oldPlainShift = loc.shiftText;

  // ① 該当行の「勤務備考」「勤務備考（休憩あり）」のみをピンポイント更新
  jokinSh.getRange(loc.rowIndex, loc.colBiko).setValue(plainShift);
  if (loc.colBreak > 0) {
    jokinSh.getRange(loc.rowIndex, loc.colBreak).setValue(breakShift);
  }

  // ② 同一行の週労働・年度内変更・当初/変更シフト期間セルのみ整合更新（他医師の行は一切不変更）
  updateSingleMasterRowShiftCols_(jokinSh, loc.rowIndex, loc.headers, plainShift, fy);

  // ③ 『医師情報』側の勤怠シート作成・更新（常勤勤怠YYYY）＆カレンダー同期API実行
  const attRes = syncIshiJohoAttendanceForDoctor_(ishiSs, jokinSh, fy, loc.rowIndex, oldPlainShift, plainShift, p.midChangeDate);

  // ④ 『年収くん』台帳へ保存し、タイトルに【期中変更】を入れたPDFを個別作成
  const repoPayload = Object.assign({}, p, {
    shiftText: plainShift,
    shiftBreakText: breakShift,
    status: '期中変更確定（医師情報連携済）',
    changeReason: p.changeReason || `期中変更（${p.midChangeDate || ''}〜）`
  });
  const saveRes = saveSingleContractRecord(fy, repoPayload);
  const pdfRes = exportPdfBySheetRow(fy, saveRes.rowIndex, {
    isMidChange: true,
    midChangeDate: p.midChangeDate || '',
    customSuffix: p.customSuffix || '',
    saveToDrive: p.saveToDrive !== false
  });

  return {
    ok: true,
    ishiSheetName: sheetName,
    ishiRowIndex: loc.rowIndex,
    attendanceSheet: attRes.attSheetName,
    calendarNotified: attRes.changedLocations,
    saveRes: saveRes,
    pdfRes: pdfRes
  };
}